import {ASSETS} from './assets';
import {clientSettings, rateLimitSettings, resetApi} from './api';
import {mockFetch} from './testFetch';
import {API_KEY_STORAGE_ERROR} from './utils';

// The client validates the asset list against the full API shape
const asset = (id: string) => ({id, symbol: id, name: id, asset_type: 'BLOCKCHAIN', external_ids: {}, blockchains: []});

describe('ASSETS function', () => {
  let mock: ReturnType<typeof mockFetch>;

  beforeEach(() => {
    // Clear localStorage before each test
    if (typeof localStorage !== 'undefined') {
      localStorage.clear();
    }

    // Retried failures (429, 5xx, network errors) should not slow the tests
    clientSettings.retryDelay = 1;
    rateLimitSettings.baseDelay = 2;
    rateLimitSettings.maxDelay = 2;
    mock = mockFetch();
    (global as any).OfficeRuntime.storage.getItem.mockReturnValue('test-api-key');

    resetApi();
  });

  afterEach(() => {
    mock.restore();
  });

  it('should return asset IDs when API call is successful', async () => {
    const mockResponse = {
      data: [asset('BTC'), asset('ETH'), asset('ADA')],
    };

    mock.onGet('/api/glassnode/v1/metadata/assets').reply(200, mockResponse);

    const result = await ASSETS(2);

    expect(result).toEqual([['BTC'], ['ETH']]);
    expect(mock.history.get).toHaveLength(1);
    expect(mock.history.get[0].params).toEqual({
      api_key: 'test-api-key',
      source: 'excel-add-in',
    });
  });

  it('should send the API key as the api_key query parameter, with no headers', async () => {
    mock.onGet('/api/glassnode/v1/metadata/assets').reply(200, {data: [asset('BTC')]});

    await ASSETS();

    const request = mock.history.get[0];
    expect(request.params.api_key).toBe('test-api-key');
    expect(request.init?.headers).toBeUndefined();
  });

  it('should return error when API key is not configured', async () => {
    (global as any).OfficeRuntime.storage.getItem.mockReturnValue(null);

    const result = await ASSETS();

    expect(result).toEqual([['Error: API key not configured. Please set your API key in the task pane.']]);
    expect(mock.history.get).toHaveLength(0);
  });

  it('should return error when API call fails with an HTTP error', async () => {
    mock.onGet('/api/glassnode/v1/metadata/assets').reply(401);

    const result = await ASSETS();

    expect(result).toEqual([['Error: HTTP error! status: 401']]);
  });

  it('should apply limit parameter correctly', async () => {
    const mockResponse = {
      data: [asset('BTC'), asset('ETH'), asset('ADA'), asset('DOT'), asset('LINK')],
    };

    mock.onGet('/api/glassnode/v1/metadata/assets').reply(200, mockResponse);

    const result = await ASSETS(3);

    expect(result).toEqual([['BTC'], ['ETH'], ['ADA']]);
    expect(result).toHaveLength(3);
  });

  it('should filter out empty IDs', async () => {
    const mockResponse = {
      data: [asset('BTC'), asset(''), asset('ETH'), asset(''), asset('ADA')],
    };

    mock.onGet('/api/glassnode/v1/metadata/assets').reply(200, mockResponse);

    const result = await ASSETS();

    expect(result).toEqual([['BTC'], ['ETH'], ['ADA']]);
    expect(result).toHaveLength(3);
  });

  it('should report an asset list that does not match the API shape as an invalid response', async () => {
    mock.onGet('/api/glassnode/v1/metadata/assets').reply(200, {data: [asset('BTC'), {id: null}]});

    expect(await ASSETS()).toEqual([['Error: Invalid response format']]);
  });

  it('should not cache a failed request', async () => {
    mock.onGet('/api/glassnode/v1/metadata/assets').replyOnce(async () => [401]);
    mock.onGet('/api/glassnode/v1/metadata/assets').reply(200, {data: [asset('BTC')]});

    expect(await ASSETS()).toEqual([['Error: HTTP error! status: 401']]);
    expect(await ASSETS()).toEqual([['BTC']]);
  });

  it('should cache requests and return same results for identical requests', async () => {
    const mockResponse = {
      data: [asset('BTC')],
    };

    mock.onGet('/api/glassnode/v1/metadata/assets').reply(200, mockResponse);

    // Make multiple identical requests
    const [result1, result2, result3] = await Promise.all([ASSETS(10), ASSETS(10), ASSETS(10)]);

    expect(result1).toEqual([['BTC']]);
    expect(result2).toEqual([['BTC']]);
    expect(result3).toEqual([['BTC']]);

    // All results should be identical (proving cache works)
    expect(result1).toEqual(result2);
    expect(result2).toEqual(result3);
  });

  describe('Status code handling', () => {
    it('should return specific error message for 429 responses', async () => {
      mock.onGet('/api/glassnode/v1/metadata/assets').reply(429);

      const result = await ASSETS();

      expect(result).toEqual([['Error: 429 rate limit exceeded - too many requests to the Glassnode API']]);
      // The first send and one after each of the six pauses
      expect(mock.history.get).toHaveLength(7);
    });

    it('should handle network errors', async () => {
      mock.onGet('/api/glassnode/v1/metadata/assets').networkError();

      const result = await ASSETS();

      expect(result[0][0]).toContain('Error:');
    });

    it('should use same cache for different limits and return consistent results', async () => {
      const mockResponse = {
        data: [asset('BTC'), asset('ETH'), asset('ADA'), asset('DOT'), asset('LINK')],
      };

      mock.onGet('/api/glassnode/v1/metadata/assets').reply(200, mockResponse);

      // Make requests with different limits
      const result1 = await ASSETS(2);
      const result2 = await ASSETS(3);
      const result3 = await ASSETS(); // no limit

      // Different results due to different slicing
      expect(result1).toEqual([['BTC'], ['ETH']]);
      expect(result2).toEqual([['BTC'], ['ETH'], ['ADA']]);
      expect(result3).toEqual([['BTC'], ['ETH'], ['ADA'], ['DOT'], ['LINK']]);

      // Verify that different limits produce different slices of the same data
      expect(result2.slice(0, 2)).toEqual(result1);
      expect(result3.slice(0, 3)).toEqual(result2);
    });
  });

  it('does not serve assets cached under a different API key', async () => {
    const getItem = (global as any).OfficeRuntime.storage.getItem as jest.Mock;
    mock.onGet('/api/glassnode/v1/metadata/assets').reply(200, {data: [asset('BTC')]});

    getItem.mockReturnValue('first-key');
    await ASSETS();
    getItem.mockReturnValue('second-key');
    await ASSETS();

    expect(mock.history.get).toHaveLength(2);
  });

  it('reports a storage failure instead of "not configured", without logging the key', async () => {
    const errorSpy = jest.spyOn(console, 'error').mockImplementation(() => undefined);
    (global as any).OfficeRuntime.storage.getItem.mockRejectedValue(new Error('storage unavailable: test-api-key'));

    const result = await ASSETS();

    expect(result[0][0]).toBe(API_KEY_STORAGE_ERROR);
    expect(mock.history.get).toHaveLength(0);
    expect(errorSpy).toHaveBeenCalled();
    expect(JSON.stringify(errorSpy.mock.calls)).not.toContain('test-api-key');
    errorSpy.mockRestore();
  });

  it('does not log the API key when a request fails', async () => {
    const errorSpy = jest.spyOn(console, 'error').mockImplementation(() => undefined);
    mock.onGet('/api/glassnode/v1/metadata/assets').networkError();

    await ASSETS();

    expect(errorSpy).toHaveBeenCalled();
    expect(JSON.stringify(errorSpy.mock.calls)).not.toContain('test-api-key');
    errorSpy.mockRestore();
  });

  it.each([-1, 1.5, NaN, Infinity])('rejects the limit %p without sending a request', async limit => {
    const result = await ASSETS(limit);

    expect(result[0][0]).toContain('limit must be a whole number');
    expect(mock.history.get).toHaveLength(0);
  });

  it('accepts a limit of 0', async () => {
    mock.onGet('/api/glassnode/v1/metadata/assets').reply(200, {data: [asset('BTC')]});

    expect(await ASSETS(0)).toEqual([]);
  });
});
