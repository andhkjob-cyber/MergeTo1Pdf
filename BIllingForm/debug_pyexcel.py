import pyexcel as pe
import traceback
p=r'C:\TLT SSIS\ExternalData\PricingUpdate\BillingPricingForm.xls'
try:
    s=pe.get_sheet(file_name=p)
    print('rows', len(s.to_array()))
except Exception as e:
    print('EXC REPR:', repr(e))
    traceback.print_exc()