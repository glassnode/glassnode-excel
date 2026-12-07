# `glassnode-excel`

[![CI](https://github.com/glassnode/glassnode-excel/actions/workflows/ci.yml/badge.svg)](https://github.com/glassnode/glassnode-excel/actions/workflows/ci.yml)
[![License](https://img.shields.io/badge/license-Apache%202.0-blue.svg)](LICENSE)

The Glassnode add-in for Microsoft Excel: `GN.ASSETS` and `GN.METRIC` formulas that pull
Glassnode's digital asset data into a spreadsheet, for Glassnode API customers.

## Overview

This Excel add-in enables users to fetch cryptocurrency metrics and data directly from Glassnode's API using custom Excel functions. Users can analyze blockchain data, market metrics, and cryptocurrency statistics without leaving their Excel environment.

## Features

- **API Key Management**: Secure storage and configuration of your Glassnode API key
- **Asset Discovery**: Retrieve available cryptocurrency assets from Glassnode
- **Metric Data**: Access comprehensive blockchain and market metrics with flexible date ranges
- **Excel Integration**: Native Excel functions that work seamlessly with Excel's calculation engine

## Functions

### `GN.ASSETS(limit?)`
Returns a list of available cryptocurrency assets from Glassnode.

**Parameters:**
- `limit` (optional): Maximum number of assets to return (default: all assets)

**Returns:** Array of asset IDs (e.g., "BTC", "ETH", "ADA")

**Example:**
```excel
=GN.ASSETS()          // Returns all available assets
=GN.ASSETS(50)        // Returns first 50 assets
```

### `GN.METRIC(asset, metric, startDate, endDate?, parameter1?, …, parameter4?, pick?)`
Fetches metric data from Glassnode API with flexible return format.

**Parameters:**
- `asset` (required): Asset ID (e.g., "BTC")
- `metric` (required): Metric path (e.g., "/addresses/active_count")
- `startDate` (required): Start date as Excel date serial number or YYYY-MM-DD string
- `endDate` (optional): End date as Excel date serial number or YYYY-MM-DD string (exclusive - data up to but not including this date)
- `parameter1` to `parameter4` (optional): Additional API parameters in "key=value" string format
- `pick` (optional): For metrics that return an object, the key to return (e.g. `"median"`)

**Optional Parameters:**
The function supports up to 4 additional parameters that are passed directly to the Glassnode API. These parameters must be provided in the format `"key=value"` as strings. Common parameters include:
- `"e=binance"` - Filter by exchange (e.g., binance, coinbase, kraken)
- `"c=usd"` - Specify currency (usd or native)
- `"network=base"` - Specify blockchain network (e.g., base, eth, arb)
- `"miner=FoundryUSAPool"` - Filter by mining pool
- And many more depending on the specific metric

`a`, `s`, `u`, `source`, `metric` and `api_key` can't be passed as parameters: the function's
own arguments set them, and the API key only comes from the task pane. `i` (resolution,
default `24h`) can be set, e.g. `"i=1h"`.

**Returns:**
- Single value when only `startDate` is provided
- Table with Date and metric columns when both dates are provided

**Examples:**

Basic usage:
```excel
=GN.METRIC("BTC", "/market/price_usd_close", DATE(2025,1,1))
// Returns single price value

=GN.METRIC("BTC", "/market/price_usd_close", DATE(2025,1,1), DATE(2025,1,31))
// Returns table with dates and prices
```

Using optional parameters:
```excel
// Single parameter - filter ETH distribution data by Binance exchange
=GN.METRIC("ETH", "/distribution/balance_exchanges", "2025-07-20", "2025-07-25", "e=binance")

// Multiple parameters - ETH distribution with exchange and network filters
=GN.METRIC("ETH", "/distribution/balance_exchanges", "2025-07-20", "2025-07-25", "e=binance", "network=base")
```


## Setup

1. **API Key Configuration**: 
   - Open the add-in task pane in Excel
   - Enter your Glassnode API key
   - The key is stored in the add-in's own storage (`OfficeRuntime.storage`) and sent only to
     `api.glassnode.com`, over HTTPS, as the `api_key` query parameter. The field masks it, and
     Remove deletes it.

2. **Function Usage**:
   - Use the functions directly in Excel cells
   - Functions support Excel's native calculation and refresh capabilities

## Contributing

See [CONTRIBUTING.md](CONTRIBUTING.md) for build, test and release steps, and
[DEVELOPMENT.md](DEVELOPMENT.md) for running the add-in locally in Excel. Changes per
version are in [CHANGELOG.md](CHANGELOG.md).

## Support

Glassnode API customers: contact Glassnode support. To report a vulnerability, see
[SECURITY.md](SECURITY.md).

## License

Apache License 2.0: see [LICENSE](LICENSE) and [NOTICE](NOTICE). Some files come from
Microsoft's Excel Custom Functions template and keep their MIT notice; NOTICE has the
details.
