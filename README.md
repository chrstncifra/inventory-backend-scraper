# API Automation Tool

This automation tool fetches OpenAPI specifications from multiple endpoints and generates an Excel file with detailed API endpoint information.

## Features

- **Multi-port Support**: Fetches API specs from multiple ports concurrently
- **Configurable**: Easy configuration via YAML file
- **Excel Output**: Generates formatted Excel files with API endpoint details
- **Error Handling**: Robust error handling with retry logic
- **Async Processing**: Fast concurrent processing using asyncio
- **Styling**: Professional Excel formatting with headers and auto-sizing

## Project Structure

```
automation/
├── config.yaml              # Configuration file
├── api_automation.py        # Main automation script
├── test_with_sample.py      # Test script using sample data
├── requirements.txt         # Python dependencies
├── response.json           # Sample API response
└── README.md              # This file
```

## Installation

1. **Install Python Dependencies**:
   ```bash
   pip install -r requirements.txt
   ```

2. **Verify Configuration**:
   Edit `config.yaml` to match your API endpoints:
   ```yaml
   api:
     base_path: "http://172.16.87.8"
     ports: [5001, 5029, 5030]
     endpoint: "/v3/api-docs"
   ```

## Usage

### 1. Main Automation Script

Run the main automation script to fetch from actual API endpoints:

```bash
python api_automation.py
```

This will:
- Fetch OpenAPI specs from all configured ports
- Process the API specifications
- Generate an Excel file (`api_endpoints_analysis.xlsx`)
- Display a summary of processed endpoints

### 2. Test with Sample Data

Test the functionality using the provided sample data:

```bash
python test_with_sample.py
```

This will:
- Process the `response.json` sample file
- Generate an Excel file (`sample_api_endpoints.xlsx`)
- Display detailed endpoint information

## Configuration

### config.yaml

```yaml
# API Configuration
api:
  base_path: "http://172.16.87.8"    # Base URL for API endpoints
  ports: [5001, 5029, 5030]          # Ports to fetch from
  endpoint: "/v3/api-docs"            # OpenAPI spec endpoint

# Output Configuration
output:
  excel_filename: "api_endpoints_analysis.xlsx"  # Output Excel filename
  sheet_name: "API Endpoints"                    # Excel sheet name

# Request Configuration
request:
  timeout: 30        # Request timeout in seconds
  retry_attempts: 3  # Number of retry attempts
  retry_delay: 2     # Delay between retries in seconds
```

## Excel Output Format

The generated Excel file contains the following columns:

| Column | Description | Example |
|--------|-------------|---------|
| **Title** | API tag/category | "Customer" |
| **Base Path** | Base API path | "/customer/v1" |
| **Endpoints** | Specific endpoint | "/{cifNumber}" |
| **Operation ID** | Operation identifier | "categoryList" |

### Sample Output

Based on the provided `response.json`, the Excel will contain:

| Title | Base Path | Endpoints | Operation ID |
|-------|-----------|-----------|--------------|
| Customer | /customer/v1 | /{cifNumber} | categoryList |
| Customer | /customer/v1 | /accounts/{cifNumber} | getAccountList |
| Customer | /customer/v1 | /account-details/{accountNumber} | getAccountDetails |

## Error Handling

The automation includes comprehensive error handling:

- **Connection Errors**: Retry logic with configurable attempts
- **Invalid JSON**: Graceful handling of malformed responses
- **Missing Data**: Logging of missing or invalid API specifications
- **Timeout Handling**: Configurable timeouts for slow endpoints

## Logging

The script provides detailed logging:

```
2024-01-15 10:30:00 - INFO - Starting API automation...
2024-01-15 10:30:01 - INFO - Fetching API spec from http://172.16.87.8:5001/v3/api-docs (attempt 1)
2024-01-15 10:30:02 - INFO - Successfully fetched API spec from port 5001
2024-01-15 10:30:03 - INFO - Excel file generated successfully: api_endpoints_analysis.xlsx
2024-01-15 10:30:03 - INFO - Total endpoints processed: 3
```

## Advanced Features

### Customization

1. **Add More Ports**: Edit the `ports` array in `config.yaml`
2. **Change Base URL**: Update `base_path` in configuration
3. **Modify Excel Format**: Edit the `generate_excel()` method in the script
4. **Add Custom Headers**: Modify the request headers in `_fetch_api_spec()`

### Extensions

The modular design allows easy extensions:

- **Authentication**: Add API key or JWT token support
- **Rate Limiting**: Implement rate limiting for API calls
- **Database Storage**: Store results in a database
- **Email Notifications**: Send results via email
- **Scheduled Execution**: Run as a scheduled task

## Troubleshooting

### Common Issues

1. **Connection Refused**:
   - Verify the API endpoints are running
   - Check firewall settings
   - Confirm port numbers are correct

2. **Timeout Errors**:
   - Increase `timeout` value in config
   - Check network connectivity
   - Verify API response times

3. **Invalid JSON Response**:
   - Check if the API endpoint returns valid OpenAPI spec
   - Verify the endpoint path is correct

4. **Excel Generation Errors**:
   - Ensure write permissions in the directory
   - Check if the file is open in another application

### Debug Mode

Enable debug logging by modifying the logging level:

```python
logging.basicConfig(level=logging.DEBUG)
```

## Performance

- **Concurrent Processing**: All API endpoints are fetched simultaneously
- **Memory Efficient**: Processes data in chunks
- **Fast Excel Generation**: Uses pandas and openpyxl for optimal performance

## Security Considerations

- **API Keys**: Store sensitive credentials in environment variables
- **Network Security**: Use HTTPS for production endpoints
- **Input Validation**: Validate all API responses before processing

## Contributing

1. Fork the repository
2. Create a feature branch
3. Make your changes
4. Add tests if applicable
5. Submit a pull request

## License

This project is licensed under the MIT License. 