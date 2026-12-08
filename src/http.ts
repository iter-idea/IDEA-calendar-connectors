import Axios, { AxiosError } from 'axios';

/**
 * A request to the external service that failed. It says only what failed (the method, the service's host, the HTTP
 * status and the error code the service gave): axios' own error carries the whole request, so the client secret, the
 * refresh token or the access token would reach whatever logs it.
 */
export class CalendarsConnectorError extends Error {
  constructor(
    message: string,
    public status?: number,
    public code?: string
  ) {
    super(message);
    this.name = 'CalendarsConnectorError';
  }
}

/**
 * The connectors' HTTP client: a failed request rejects with a `CalendarsConnectorError`, never with axios' error.
 */
export const HTTP = Axios.create();

HTTP.interceptors.response.use(undefined, (error: AxiosError) => {
  const status = error.response?.status;
  const data: any = error.response?.data;
  const code =
    typeof data?.error === 'string'
      ? data.error
      : (data?.error?.status ?? data?.error?.errors?.[0]?.reason ?? data?.error?.code);
  let host = 'the external service';
  try {
    host = new URL(error.config?.url).host;
  } catch (_) {
    // keep the generic name
  }
  const message = `${error.config?.method?.toUpperCase() ?? 'Request'} to ${host} failed`.concat(
    status ? ` with status ${status}` : ` (${error.code ?? 'no response'})`,
    code !== undefined && code !== null ? ` (${code})` : ''
  );
  return Promise.reject(new CalendarsConnectorError(message, status, code ? String(code) : undefined));
});
