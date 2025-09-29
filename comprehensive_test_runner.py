#!/usr/bin/env python3
"""
Comprehensive Test Runner for Microsoft Excel Accessibility Tool
Tests the complete workflow: violations → fixes → validation
"""
import os
import sys
import subprocess
import json
import time
from pathlib import Path

class AccessibilityTestRunner:
    """Comprehensive test runner for accessibility tool"""
    
    def __init__(self):
        self.test_results = []
        self.test_files = []
        
    def run_test_suite(self):
        """Run complete test suite"""
        print("=" * 80)
        print("MICROSOFT EXCEL ACCESSIBILITY TOOL - COMPREHENSIVE TEST SUITE")
        print("=" * 80)
        
        # Test 1: Create test file with violations
        self.test_1_create_violations()
        
        # Test 2: Analyze violations
        self.test_2_analyze_violations()
        
        # Test 3: Apply fixes
        self.test_3_apply_fixes()
        
        # Test 4: Validate fixes
        self.test_4_validate_fixes()
        
        # Test 5: Test specific rules
        self.test_5_specific_rules()
        
        # Generate final report
        self.generate_final_report()
        
        # Cleanup
        self.cleanup_test_files()
    
    def test_1_create_violations(self):
        """Test 1: Create Excel file with accessibility violations"""
        print("\n" + "=" * 60)
        print("TEST 1: Creating Excel file with accessibility violations")
        print("=" * 60)
        
        try:
            # Run the test rules script to create violations
            result = subprocess.run([
                sys.executable, "test_accessibility_rules.py", "--create-test"
            ], capture_output=True, text=True, timeout=30)
            
            if result.returncode == 0:
                print("✅ Successfully created test file with violations")
                self.test_results.append({
                    'test': 'create_violations',
                    'status': 'PASS',
                    'message': 'Test file created successfully'
                })
            else:
                print(f"❌ Failed to create test file: {result.stderr}")
                self.test_results.append({
                    'test': 'create_violations',
                    'status': 'FAIL',
                    'message': f'Error: {result.stderr}'
                })
                
        except Exception as e:
            print(f"❌ Exception in test 1: {e}")
            self.test_results.append({
                'test': 'create_violations',
                'status': 'FAIL',
                'message': f'Exception: {e}'
            })
    
    def test_2_analyze_violations(self):
        """Test 2: Analyze Excel file for violations"""
        print("\n" + "=" * 60)
        print("TEST 2: Analyzing Excel file for accessibility violations")
        print("=" * 60)
        
        test_file = "test_accessibility_violations.xlsx"
        if not os.path.exists(test_file):
            print(f"❌ Test file {test_file} not found")
            self.test_results.append({
                'test': 'analyze_violations',
                'status': 'FAIL',
                'message': 'Test file not found'
            })
            return
        
        try:
            # Run analysis
            result = subprocess.run([
                sys.executable, "microsoft_accessibility_tool.py", test_file
            ], capture_output=True, text=True, timeout=30)
            
            if result.returncode == 0:
                print("✅ Successfully analyzed violations")
                print("Analysis output:")
                print(result.stdout)
                
                # Check if violations were found
                if "VIOLATIONS FOUND" in result.stdout:
                    self.test_results.append({
                        'test': 'analyze_violations',
                        'status': 'PASS',
                        'message': 'Violations detected successfully'
                    })
                else:
                    self.test_results.append({
                        'test': 'analyze_violations',
                        'status': 'FAIL',
                        'message': 'No violations detected (expected violations)'
                    })
            else:
                print(f"❌ Analysis failed: {result.stderr}")
                self.test_results.append({
                    'test': 'analyze_violations',
                    'status': 'FAIL',
                    'message': f'Error: {result.stderr}'
                })
                
        except Exception as e:
            print(f"❌ Exception in test 2: {e}")
            self.test_results.append({
                'test': 'analyze_violations',
                'status': 'FAIL',
                'message': f'Exception: {e}'
            })
    
    def test_3_apply_fixes(self):
        """Test 3: Apply accessibility fixes"""
        print("\n" + "=" * 60)
        print("TEST 3: Applying accessibility fixes")
        print("=" * 60)
        
        test_file = "test_accessibility_violations.xlsx"
        fixed_file = "test_accessibility_fixed.xlsx"
        
        if not os.path.exists(test_file):
            print(f"❌ Test file {test_file} not found")
            self.test_results.append({
                'test': 'apply_fixes',
                'status': 'FAIL',
                'message': 'Test file not found'
            })
            return
        
        try:
            # Apply fixes
            result = subprocess.run([
                sys.executable, "microsoft_accessibility_tool.py", test_file, "--fix", "--output", fixed_file
            ], capture_output=True, text=True, timeout=60)
            
            if result.returncode == 0:
                print("✅ Successfully applied fixes")
                print("Fix output:")
                print(result.stdout)
                
                # Check if fixed file was created
                if os.path.exists(fixed_file):
                    self.test_results.append({
                        'test': 'apply_fixes',
                        'status': 'PASS',
                        'message': 'Fixes applied successfully'
                    })
                    self.test_files.append(fixed_file)
                else:
                    self.test_results.append({
                        'test': 'apply_fixes',
                        'status': 'FAIL',
                        'message': 'Fixed file not created'
                    })
            else:
                print(f"❌ Fix application failed: {result.stderr}")
                self.test_results.append({
                    'test': 'apply_fixes',
                    'status': 'FAIL',
                    'message': f'Error: {result.stderr}'
                })
                
        except Exception as e:
            print(f"❌ Exception in test 3: {e}")
            self.test_results.append({
                'test': 'apply_fixes',
                'status': 'FAIL',
                'message': f'Exception: {e}'
            })
    
    def test_4_validate_fixes(self):
        """Test 4: Validate that fixes were applied correctly"""
        print("\n" + "=" * 60)
        print("TEST 4: Validating applied fixes")
        print("=" * 60)
        
        fixed_file = "test_accessibility_fixed.xlsx"
        
        if not os.path.exists(fixed_file):
            print(f"❌ Fixed file {fixed_file} not found")
            self.test_results.append({
                'test': 'validate_fixes',
                'status': 'FAIL',
                'message': 'Fixed file not found'
            })
            return
        
        try:
            # Analyze the fixed file
            result = subprocess.run([
                sys.executable, "microsoft_accessibility_tool.py", fixed_file
            ], capture_output=True, text=True, timeout=30)
            
            if result.returncode == 0:
                print("✅ Successfully validated fixes")
                print("Validation output:")
                print(result.stdout)
                
                # Check if compliance score improved
                if "Compliance Score: 100/100" in result.stdout or "Microsoft Compliant: YES" in result.stdout:
                    self.test_results.append({
                        'test': 'validate_fixes',
                        'status': 'PASS',
                        'message': 'All violations fixed successfully'
                    })
                else:
                    self.test_results.append({
                        'test': 'validate_fixes',
                        'status': 'FAIL',
                        'message': 'Some violations remain unfixed'
                    })
            else:
                print(f"❌ Validation failed: {result.stderr}")
                self.test_results.append({
                    'test': 'validate_fixes',
                    'status': 'FAIL',
                    'message': f'Error: {result.stderr}'
                })
                
        except Exception as e:
            print(f"❌ Exception in test 4: {e}")
            self.test_results.append({
                'test': 'validate_fixes',
                'status': 'FAIL',
                'message': f'Exception: {e}'
            })
    
    def test_5_specific_rules(self):
        """Test 5: Test specific accessibility rules"""
        print("\n" + "=" * 60)
        print("TEST 5: Testing specific accessibility rules")
        print("=" * 60)
        
        try:
            # Run the rules test suite
            result = subprocess.run([
                sys.executable, "test_accessibility_rules.py", "--file", "test_accessibility_fixed.xlsx"
            ], capture_output=True, text=True, timeout=30)
            
            if result.returncode == 0:
                print("✅ Successfully tested specific rules")
                print("Rules test output:")
                print(result.stdout)
                
                # Check if most rules passed
                if "Success Rate: 100.0%" in result.stdout or "Success Rate: 90.0%" in result.stdout:
                    self.test_results.append({
                        'test': 'specific_rules',
                        'status': 'PASS',
                        'message': 'Most accessibility rules passed'
                    })
                else:
                    self.test_results.append({
                        'test': 'specific_rules',
                        'status': 'FAIL',
                        'message': 'Too many rules failed'
                    })
            else:
                print(f"❌ Rules test failed: {result.stderr}")
                self.test_results.append({
                    'test': 'specific_rules',
                    'status': 'FAIL',
                    'message': f'Error: {result.stderr}'
                })
                
        except Exception as e:
            print(f"❌ Exception in test 5: {e}")
            self.test_results.append({
                'test': 'specific_rules',
                'status': 'FAIL',
                'message': f'Exception: {e}'
            })
    
    def generate_final_report(self):
        """Generate final test report"""
        print("\n" + "=" * 80)
        print("FINAL TEST REPORT")
        print("=" * 80)
        
        total_tests = len(self.test_results)
        passed_tests = len([r for r in self.test_results if r['status'] == 'PASS'])
        failed_tests = len([r for r in self.test_results if r['status'] == 'FAIL'])
        
        print(f"Total Tests: {total_tests}")
        print(f"Passed: {passed_tests} ✅")
        print(f"Failed: {failed_tests} ❌")
        print(f"Success Rate: {(passed_tests/total_tests)*100:.1f}%")
        
        print(f"\n{'='*80}")
        print("DETAILED TEST RESULTS")
        print(f"{'='*80}")
        
        for i, result in enumerate(self.test_results, 1):
            status_icon = "✅" if result['status'] == 'PASS' else "❌"
            print(f"{i:2d}. {status_icon} {result['test'].upper()}: {result['message']}")
        
        # Save comprehensive report
        report_data = {
            'test_suite': 'Microsoft Excel Accessibility Tool',
            'timestamp': time.strftime('%Y-%m-%d %H:%M:%S'),
            'summary': {
                'total_tests': total_tests,
                'passed': passed_tests,
                'failed': failed_tests,
                'success_rate': (passed_tests/total_tests)*100
            },
            'results': self.test_results
        }
        
        report_file = "comprehensive_test_report.json"
        with open(report_file, 'w', encoding='utf-8') as f:
            json.dump(report_data, f, indent=2)
        
        print(f"\nComprehensive report saved to: {report_file}")
        
        # Overall assessment
        if passed_tests == total_tests:
            print(f"\n🎉 ALL TESTS PASSED! The accessibility tool is working perfectly.")
        elif passed_tests >= total_tests * 0.8:
            print(f"\n✅ Most tests passed. The tool is working well with minor issues.")
        else:
            print(f"\n⚠️  Multiple test failures. The tool needs attention.")
    
    def cleanup_test_files(self):
        """Clean up test files"""
        print(f"\n{'='*60}")
        print("CLEANUP")
        print(f"{'='*60}")
        
        files_to_clean = [
            "test_accessibility_violations.xlsx",
            "test_accessibility_fixed.xlsx",
            "accessibility_test_report.json"
        ]
        
        for file in files_to_clean:
            if os.path.exists(file):
                try:
                    os.remove(file)
                    print(f"✅ Cleaned up: {file}")
                except Exception as e:
                    print(f"❌ Failed to clean up {file}: {e}")

def main():
    print("Starting comprehensive accessibility test suite...")
    
    # Check if required files exist
    required_files = [
        "microsoft_accessibility_tool.py",
        "test_accessibility_rules.py"
    ]
    
    missing_files = [f for f in required_files if not os.path.exists(f)]
    if missing_files:
        print(f"❌ Missing required files: {missing_files}")
        print("Please ensure all required files are present before running tests.")
        sys.exit(1)
    
    # Run test suite
    runner = AccessibilityTestRunner()
    runner.run_test_suite()

if __name__ == "__main__":
    main()
