#!/usr/bin/env python3
"""
API Automation Script
Fetches OpenAPI specifications from multiple endpoints and generates Excel analysis.
"""

import asyncio
import aiohttp
import yaml
import json
import logging
from pathlib import Path
from typing import Dict, List, Optional, Tuple
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
import time
from datetime import datetime

# Configure logging
logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s - %(levelname)s - %(message)s'
)
logger = logging.getLogger(__name__)


class APIAutomation:
    def __init__(self, config_path: str = "config.yaml"):
        """Initialize the API automation with configuration."""
        self.config = self._load_config(config_path)
        self.session = None
        self.results = []
        self.connection_summary = {
            'successful': [],
            'failed': [],
            'total_ports': len(self.config['api']['ports'])
        }

    def _load_config(self, config_path: str) -> Dict:
        """Load configuration from YAML file."""
        try:
            with open(config_path, 'r') as file:
                return yaml.safe_load(file)
        except FileNotFoundError:
            logger.error(f"Configuration file {config_path} not found!")
            raise
        except yaml.YAMLError as e:
            logger.error(f"Error parsing configuration file: {e}")
            raise

    async def _create_session(self):
        """Create aiohttp session with timeout configuration."""
        timeout = aiohttp.ClientTimeout(total=self.config['request']['timeout'])
        self.session = aiohttp.ClientSession(timeout=timeout)

    async def _close_session(self):
        """Close aiohttp session."""
        if self.session:
            await self.session.close()

    async def _fetch_api_spec(self, url: str, port: int) -> Optional[Dict]:
        """Fetch OpenAPI specification from a given URL with retry logic."""
        full_url = f"{url}:{port}{self.config['api']['endpoint']}"
        
        for attempt in range(self.config['request']['retry_attempts']):
            try:
                logger.info(f"Fetching API spec from {full_url} (attempt {attempt + 1})")
                
                async with self.session.get(full_url) as response:
                    if response.status == 200:
                        data = await response.json()
                        logger.info(f"Successfully fetched API spec from port {port}")
                        return data
                    else:
                        logger.warning(f"HTTP {response.status} from {full_url}")
                        
            except aiohttp.ClientError as e:
                logger.warning(f"Connection error for {full_url}: {e}")
            except json.JSONDecodeError as e:
                logger.error(f"Invalid JSON response from {full_url}: {e}")
            except Exception as e:
                logger.error(f"Unexpected error fetching {full_url}: {e}")
            
            if attempt < self.config['request']['retry_attempts'] - 1:
                await asyncio.sleep(self.config['request']['retry_delay'])
        
        logger.error(f"Failed to fetch API spec from port {port} after all retry attempts")
        return None

    def _extract_path_info(self, path: str, path_data: Dict, api_title: str = '') -> List[Dict]:
        """Extract information from a single API path."""
        path_info = []
        
        for method, method_data in path_data.items():
            if method.lower() in ['get', 'post', 'put', 'delete', 'patch']:
                # Extract base path (everything before the first parameter)
                base_path = path.split('/{')[0] if '/{' in path else path
                
                # Extract endpoint (the part after base path)
                endpoint = path[len(base_path):] if path != base_path else ""
                
                # Get tags title (first tag)
                tags_title = method_data.get('tags', [''])[0] if method_data.get('tags') else ''
                
                path_info.append({
                    'title': api_title,  # From info.title
                    'port': '',  # Will be set later
                    'tags_title': tags_title,
                    'method': method.upper(),
                    'full_path': path,
                    'operation_id': method_data.get('operationId', '')
                })
        
        return path_info

    def _process_api_spec(self, spec_data: Dict, port: int) -> List[Dict]:
        """Process OpenAPI specification and extract endpoint information."""
        processed_data = []
        
        if not spec_data or 'paths' not in spec_data:
            logger.warning(f"No valid paths found in API spec from port {port}")
            return processed_data
        
        # Get API title from info
        api_title = spec_data.get('info', {}).get('title', 'Unknown API')
        
        for path, path_data in spec_data['paths'].items():
            try:
                path_info_list = self._extract_path_info(path, path_data, api_title)
                for path_info in path_info_list:
                    path_info['port'] = port
                    path_info['server_url'] = f"{self.config['api']['base_path']}:{port}"
                    processed_data.append(path_info)
            except Exception as e:
                logger.error(f"Error processing path {path}: {e}")
        
        return processed_data

    async def fetch_all_specs(self):
        """Fetch OpenAPI specifications from all configured ports."""
        await self._create_session()
        
        try:
            tasks = []
            for port in self.config['api']['ports']:
                task = self._fetch_api_spec(self.config['api']['base_path'], port)
                tasks.append(task)
            
            # Fetch all specs concurrently
            specs = await asyncio.gather(*tasks, return_exceptions=True)
            
            # Process results and track connection status
            for i, spec in enumerate(specs):
                port = self.config['api']['ports'][i]
                
                if isinstance(spec, Exception):
                    logger.error(f"Exception fetching spec from port {port}: {spec}")
                    self.connection_summary['failed'].append({
                        'port': port,
                        'url': f"{self.config['api']['base_path']}:{port}{self.config['api']['endpoint']}",
                        'error': str(spec),
                        'status': 'exception'
                    })
                    continue
                
                if spec:
                    processed_data = self._process_api_spec(spec, port)
                    self.results.extend(processed_data)
                    self.connection_summary['successful'].append({
                        'port': port,
                        'url': f"{self.config['api']['base_path']}:{port}{self.config['api']['endpoint']}",
                        'endpoints_found': len(processed_data),
                        'status': 'success'
                    })
                else:
                    logger.warning(f"No data received from port {port}")
                    self.connection_summary['failed'].append({
                        'port': port,
                        'url': f"{self.config['api']['base_path']}:{port}{self.config['api']['endpoint']}",
                        'error': 'No data received after all retry attempts',
                        'status': 'no_data'
                    })
        
        finally:
            await self._close_session()

    def generate_excel(self):
        """Generate Excel file with the extracted API information."""
        if not self.results:
            logger.warning("No data to export to Excel")
            return
        
        # Create DataFrame
        df = pd.DataFrame(self.results)
        
        # Reorder columns as requested
        excel_columns = ['title', 'port', 'tags_title', 'method', 'full_path', 'operation_id']
        df_excel = df[excel_columns].copy()
        
        # Rename columns for better readability
        df_excel.columns = ['Title', 'Port', 'Tags Title', 'Method', 'Full Path', 'Operation ID']
        
        # Create Excel file
        filename = self.config['output']['excel_filename']
        sheet_name = self.config['output']['sheet_name']
        
        with pd.ExcelWriter(filename, engine='openpyxl') as writer:
            df_excel.to_excel(writer, sheet_name=sheet_name, index=False)
            
            # Get the workbook and worksheet for styling
            workbook = writer.book
            worksheet = writer.sheets[sheet_name]
            
            # Apply styling
            self._apply_excel_styling(worksheet)
        
        logger.info(f"Excel file generated successfully: {filename}")
        logger.info(f"Total endpoints processed: {len(self.results)}")

    def generate_json(self):
        """Generate JSON file with timestamped filename for endpoint tracking."""
        if not self.results:
            logger.warning("No data to export to JSON")
            return
        
        # Create timestamp for filename
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        json_filename = f"api_endpoints_{timestamp}.json"
        
        # Prepare JSON data
        json_data = {
            "generated_at": datetime.now().isoformat(),
            "total_endpoints": len(self.results),
            "endpoints": []
        }
        
        for result in self.results:
            endpoint_data = {
                "name": result['title'],
                "port": result['port'],
                "tags_title": result['tags_title'],
                "method": result['method'],
                "full_path": result['full_path'],
                "operation_id": result['operation_id']
            }
            json_data["endpoints"].append(endpoint_data)
        
        # Write JSON file
        with open(json_filename, 'w', encoding='utf-8') as f:
            json.dump(json_data, f, indent=2, ensure_ascii=False)
        
        logger.info(f"JSON file generated successfully: {json_filename}")
        logger.info(f"Total endpoints in JSON: {len(self.results)}")
        
        return json_filename

    def generate_connection_summary(self):
        """Generate a connection summary report."""
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        summary_filename = f"connection_summary_{timestamp}.txt"
        
        with open(summary_filename, 'w', encoding='utf-8') as f:
            f.write("=" * 60 + "\n")
            f.write("API CONNECTION SUMMARY REPORT\n")
            f.write("=" * 60 + "\n")
            f.write(f"Generated at: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}\n")
            f.write(f"Total ports configured: {self.connection_summary['total_ports']}\n")
            f.write(f"Successful connections: {len(self.connection_summary['successful'])}\n")
            f.write(f"Failed connections: {len(self.connection_summary['failed'])}\n")
            f.write("=" * 60 + "\n\n")
            
            # Successful connections
            if self.connection_summary['successful']:
                f.write("✅ SUCCESSFUL CONNECTIONS:\n")
                f.write("-" * 40 + "\n")
                for conn in self.connection_summary['successful']:
                    f.write(f"Port: {conn['port']}\n")
                    f.write(f"URL: {conn['url']}\n")
                    f.write(f"Endpoints found: {conn['endpoints_found']}\n")
                    f.write("-" * 20 + "\n")
                f.write("\n")
            
            # Failed connections
            if self.connection_summary['failed']:
                f.write("❌ FAILED CONNECTIONS:\n")
                f.write("-" * 40 + "\n")
                for conn in self.connection_summary['failed']:
                    f.write(f"Port: {conn['port']}\n")
                    f.write(f"URL: {conn['url']}\n")
                    f.write(f"Status: {conn['status']}\n")
                    f.write(f"Error: {conn['error']}\n")
                    f.write("-" * 20 + "\n")
                f.write("\n")
            
            # Summary
            f.write("SUMMARY:\n")
            f.write("-" * 20 + "\n")
            f.write(f"Active APIs: {len(self.connection_summary['successful'])} ports\n")
            f.write(f"Deprecated/Inactive: {len(self.connection_summary['failed'])} ports\n")
            
            if self.connection_summary['failed']:
                f.write("\nPORTS TO CHECK MANUALLY:\n")
                for conn in self.connection_summary['failed']:
                    f.write(f"  - Port {conn['port']}: {conn['error']}\n")
        
        logger.info(f"Connection summary generated: {summary_filename}")
        return summary_filename

    def _apply_excel_styling(self, worksheet):
        """Apply styling to the Excel worksheet."""
        # Header styling
        header_font = Font(bold=True, color="FFFFFF")
        header_fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
        
        for cell in worksheet[1]:
            cell.font = header_font
            cell.fill = header_fill
            cell.alignment = Alignment(horizontal="center", vertical="center")
        
        # Auto-adjust column widths
        for column in worksheet.columns:
            max_length = 0
            column_letter = column[0].column_letter
            
            for cell in column:
                try:
                    if len(str(cell.value)) > max_length:
                        max_length = len(str(cell.value))
                except:
                    pass
            
            adjusted_width = min(max_length + 2, 50)  # Cap at 50 characters
            worksheet.column_dimensions[column_letter].width = adjusted_width

    def print_summary(self):
        """Print a summary of the processed data."""
        if not self.results:
            logger.info("No data processed")
            return
        
        logger.info("=" * 60)
        logger.info("API AUTOMATION SUMMARY")
        logger.info("=" * 60)
        
        # Group by port
        by_port = {}
        for result in self.results:
            port = result['port']
            if port not in by_port:
                by_port[port] = []
            by_port[port].append(result)
        
        for port, endpoints in by_port.items():
            logger.info(f"\nPort {port}: {len(endpoints)} endpoints")
            for endpoint in endpoints:
                logger.info(f"  {endpoint['method']} {endpoint['full_path']}")
        
        logger.info(f"\nTotal endpoints processed: {len(self.results)}")
        logger.info("=" * 60)


async def main():
    """Main function to run the API automation."""
    try:
        # Initialize automation
        automation = APIAutomation()
        
        # Fetch all API specifications
        logger.info("Starting API automation...")
        await automation.fetch_all_specs()
        
        # Generate Excel file
        automation.generate_excel()
        
        # Generate JSON file
        json_filename = automation.generate_json()
        
        # Generate connection summary
        summary_filename = automation.generate_connection_summary()
        
        # Print summary
        automation.print_summary()
        
    except Exception as e:
        logger.error(f"Error in main execution: {e}")
        raise


if __name__ == "__main__":
    asyncio.run(main()) 