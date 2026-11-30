import os
import re
import datetime
import uuid
import json
import tempfile
import urllib.request
from collections import defaultdict
from flask import Flask, render_template_string, request, jsonify, send_file
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

app = Flask(__name__)

TEMP_BASE = tempfile.gettempdir()
UPLOAD_DIR = os.path.join(TEMP_BASE, "wdf_uploads")
EXPORT_DIR = os.path.join(TEMP_BASE, "wdf_exports")
os.makedirs(UPLOAD_DIR, exist_ok=True)
os.makedirs(EXPORT_DIR, exist_ok=True)

BATCH_CACHE = {}

# Webhook Apps Script resmi dari pengguna
DEFAULT_WEBHOOK_URL = "https://script.google.com/macros/s/AKfycbznS-ya3TvKPVfYJsXKNEp8FtdR9MpxbjO7K-DqXoPTv9modtgxeeutgwd_PTFke5puFA/exec"

FERNOVA_LOGO_DATA_URI = "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAHgAAABQCAYAAADSm7GJAAAjQElEQVR42u19eZgdRbn3762q7j77LMlkTyYm7AEXAioIJEFRPr3iFZ0B/Iig+MBVRMAry72IkwG3644BL0bFDUVmNILsS8giYMBBthBIQvZlksxk1rN1d1W93x/dJzmMCUQBmfBNPU8/c6a7urZfvXtVNTCSXr/ETGAWIwPxJgWXRkbhTQuuJABoY3fcZn8u2liODMqbhGpnMSsCgNs4e+qAuf+4Tn0bADTxCMhvDqoFoDqCd/1bv3n6YmYe/2JwMQDMYlYjg3QgpjaWzBxh28TJg9eaaz6aN/6lzHxqgQ2e5DmVfCODdSBpxy2sqrWohmXhx0/cpp89l5nP8014Zon1kdvMLizsH0WVd96ANMI29g9RQgsIgABgQWQBaEaLyP5q3ocmv81+sXGqmF2fAoqDNihaoJyEuzPPj+P0ml1fYRat0TsjAP8LEwEc4xffmYeIymaA8Nzu34xmMmgFA4hAaipOEYe5p02eSedOPhozc3UCXLa6KwAsoDSguxXQP2jvAoDWJfHEGAH4NQSvpYWaVs6gnUc0EAAsBYCVXYz2JgsQR7DSbqjxUqiHUrCLi/yDUOudAIkPZibYOZOPFbn6sQAZqwd7wCwgrQB8BgcEZ8eALfg9+k8AgCVvDLgv7doBnlpaWsQSQIxZOYPb25vNy2YWAIQEQq3wFzhYCwe7kEQXErBBDViMER5Nkkk6VCZwhHBwhJWYKnJC5cYC9aMYyrUhGSKpIEgBVgCagBKgi0nh7uo0f/SPVqeDWeANYs9vBoCpqa1NHNHUxNUyrqmlze3x6yYVkJ42oL3ppURqmkmmxwnIOkhR26uRKvkioa1yIRyPPM8lqRLCgeumkJQ1gkQaEIloMtgAoNByMofQ9UAkWAhJ5DjRPLES0AIICPAFzKAUTmGLfj9mOw+AWYLIjAD8j1onbW3yjOZmU+GpTZdefxCsd0qhHM4aCGhmQXuTS0h5BZtCiR0EcKGtghEurEzCOmlwIgNKZSGTCcikgMoBMstWZmApLayFhc4zwRK5CZBSTEIRpMOQiiAcADG4oQBCwcZPSVXstY+bu8TxAIDWN456D0iAW1paxLx585iIGIB76bd+/2HfD87r6to1K18yqYFCgMEyUAwJZU5oH2kbyAy0TME6KWIvF/1N5MBeGiKZgkwqqCTg5kCUYTIuwfcBWwQEAcJjKI+gHEAohnAAoQhQDKsAKwkBMUJJJkgKJ9yqP4T3O3e/0dR7wAHcxiyb4wG75sd3nOkq97+37eg5avOmTejZ1YuyFoGPFAVIko+kKFMagcgikClYlYJx0rBOBkhkwIks4HhwMgpejYBIgS0sFQcAvxSxZpkApAsWLiBdJuEA0gGEG1GuVYCRgFUEDTamVjphl1nE71Xve6Nl7wGnRTOzJCIz9/IbDv8/J5/wg66e/vc/9eRT2N65I9SWIJyEkMJRwnoAJ2EpBRZpQKYhYmDJzYKcDNhJQ6aTcGsFVBqwvo/BtYbKeQ9QkiltQSkmNgQbMIHBzICwgLXExEyQgLUxyIbZupJMvy3zNn3hcCKbAwFgYmZBROb6WxbPbZzSeP3zq9bkOh7/a2itpUQyKX0tYDSB4AIiBaY0QBlAZgGVAZws4GRhnRxkNofEKAFIjaCnG30rB6H7BODUArUeKBkRHQfElgFyCZYiVscGbC0TMcAqck5Zy7CCtMnC43X8n5ibWIW2N541HygA7wb3pj91tBx68NR59973EK9buy5Mp1LSD0KUQ4ZQCpIUhEyAOA0gDZZZwMnBiixCVQc5qgG5URLSDKCwdj0KG3ZBlx0gUQNk6oGEGwGrI/ZMzAQCWxCIATLMpAgAgcBgS5HnQ1PIE4SHbbYdn1A/xGJWmEN6hIL3Iy1evFgSkf7VXR3feNtRR1z5x9vvDXu6doi6mqws+yGkcqEAWKOgpQeySRCnwSIHpiy0qIOon4hRo1PgwlYMLn8OAxs7YUIHyIwCMjnAS+4RqgwgZIIgZgYgQLBgZiZSADGYCGCKwGXDIY+XHnfZ5fyg+HS8esMMpzEctgC3LF6s5syZo+ffsuSKY95+5JUPLFoWhKVBmcmkqVz22XEUDIg0EUg4EJwCIQ2iLNhmgPRk1IwbDzG4CT1LHsaudVtgKQHkYmDdJCAcgByAROTEsswwBIQAGMyIcK/oo8xMBAIJgBmhHSc99JoneZH8MBZQHg0s0Eo8AvB+2LjNc+boq6/744fnHP+Obz79zDNhcXBAppMJKpTKcByHLCk4RNBCQhkXIWUgOA1L9ciMmY6ULaJz2c3YuXIFLFwg1wBK5MAyAQgPkF4MsIgo15rIY2EloDm+R4BkAkcUG/+1EGBMFB56zEP823wT7q/tQQuLN9rmPSAAbmlpEU1NTXzahfMnfOiUd9/U19dne7q7KZtJUL5QhOs40QhLwEoBYxwYm0BJJyFSk6iudiy2Pr2U1z38EPyyBrKjQW42snfgROAKByAZCVsGwBypxMYShIh81BzFIjjSBKIfBgYp6VAGwFb9fb5YXQ7U6uEK7rAEeMaMeURE5g8PPfudyePHjF726PIgl06ofKEM13EiwSgZ0ICREtq4gE4gO3Y6dNHnJ9uvx441a4BMHShbBxYumFQkZ4UbgStk5AKwFUq1gLEAGUAIADK2dBhswNAgNEiNOrjU17td7PLON9em7wAztbW3yeZmMsNV1Knh534kc8X3f3/SO2a85ayt27aESUeqkpbwXAVjLZgkWETeIy0V/NDFqIkHYfWq1Vhyy2/h+xqiZhSYXDDLyDOxmx2rmCUT73bysIlUZ5YAS4ZhQDNYMFCrQI1gMR7G7iy69PDfVqt7H/xo0NO6Ei2s2tqbubm5fdiCO+wAbmpq4mYAJ848vHVUTRqbN25GwlXQOoQ2Cq5hWFhYQTBGQgoXoydOwdIHl2HZHxYCiTREugYMCZYeIBMg4UUUTHK3xwRsAGMYQhOMie0iD0CKkJZQE4H6g2Enjivb/vXd7pY7d4IfeW5h+sVfnj+IRbtmnv9jp2M2Mc2Byd9T94G00h10yuAuZlCsYI8AvDfqJSJz0bW/Ov7IQybPHujvM46EDKWE6yiE2kA5Cg4YVgpYo9AwbiJuX3g3li28E6JuNFgmwBCAUCBSu8VrBGCSoTIEN0dws4CXBZI5IJEB0gJUA0ZNgR2vx+aKnSL58IDavFKh54X+LegJvmIHP/nzQQGc/5nznR//+AJDBBvc3/gfVFd3DvJPncjMFPvHRyh4H9QLADj+6MPPaxybxYatXUZJqaQUUFLBUQahIRgAOiTUNUzE7269B8vaboccPQaWFBgCJJzIe+XWAU4O5CQBqQCyROgFBzsBzYwyM3p8Cy4Dtkwo9ysuKwoKo9AdTkK3rl8DN3VT5qjxP83feVh3U1OTvOJ968QxFywIFywgBL+iLzvHHnGt2dg7j+ZA8+LZCoAeAXgfi9gEkWmcdU5t48T6DzMzjNZSySiaI6WAUgquJQTaoG7sBCy888946He3QdbXwzIidpwYDahcRLb5baDyU+Cgh+EPWlif2RoCkQS5EiIVuTJlLSBqAHdsQOmD16D2oIed2kl3HH1e+qHHmqlUeBG47qKLvIvnz/fb22HKP80e6niD14l3v/sD4LrQPHbPQoCA2UtHtOh9suf2dtEMmI984JQTpjeObygHoQazEEJASgFJBCUlhGCMGjsKSx9fhYU//Q1kTQZWJgB3VKRADW4HFzsAv5thQwOpCCrlwMlIcmojLZqkhUxuI5XZyM6o9STqVlF6yjOy/oTnPnJnbl07kQkB/OVe0BcuusibP/96/+L5833+Rk2dmWIukm74nzj4iBwOOs7YFY90uBdgBfNXBFHrCMD7Sg0N0bqp6RPqTxpTm+T+gYIFWBAAIQSEiCJv6XQa67cPYMEPfgZKJMGJMZGp078WXO4EOLBwkoxUnUNORkI6IFAXhHyaIB6HTD4hrFoVqsZNvOqKweo2GABt7ZDNLS1ue+tXAyLDwHyfv4qJZnpurk2Iz8oaZwrXTQS/ZWZZlLsSvGnljQQwL2mVAEYA3leaPXu2BYCxo2uPBkB+GEYmDFEEsJSQggEniet/+BMUB33I2gbY/GZweQcgYOFlQN5YBZUEAdtYOPc6RLe7Mv1oYfWC7krwO1a8aMlsqHmYhaVLlxiGZIBBzWyAVsMXYpQ+JnMiahMfswn5QZmT9TAStq4hwOhJJFzy7Oqn1ssHB9uZmYZL5Gi4AkxSkAXg1tWkpwKANZaIKJK/QoAB1NXX4Cc3L8YLT66DzAqY3mcAAaZk1pCXcclJAUQdgtwfJV3v9vzKn/VYACUAjJfaLkTMkUK0FPxpyvpT3QkyhUNFnXc0arx32ZR7tKp1xkARUDSwVgTI5KRIZhWE0ihvIt6y/lv0fZT4NFI0DJWrYQMwx8YjMjNznqvq43sRwEIC0MikE3hxYzdu/tV9EE4/bDkPkUhZ6WWETORcgFaQk7jmlzPKC89qv9kMxqDGkV2sn8WJ8Qk0yqQ8mByeLjOYYtL0FsrRJFurJjppMUY0eAp1CcBzomBDXxBaa4GEI+B6ClIBTAai6Jo1G5+Vv8jfxNwiQK0jjo6XS/PmzSMAfNCxM2s8V6URy92IgglEBMdL4bof/RzlXSuh6pIQTq1xklmHpBuwcL4x3ZHffu6ZXxeaV+5hxOWT+HClxMkwOJks3oYQU4RnHTgMeASZJaBWAkkBQDC6dWi7BxmwBE8IJJVE2gVAEADAli37oD4DuaHrc9ROAbe3ShqmsnfY2cH1o7Oeo6QCYIUgSCFgrMWYMfVY8Is/YfkDC+E21EI5Ke1lalySzhpp6dye52559Jm4jHwjxiWOlU0EPgNF+06hrQMQYBg2WugeWkkMhwBNhC4mmJAEW1iXJTICIi0BR0Sml2XAGFhjgVJei4Y6T7/Q/TWnufdhbmuSNMzdlMMK4CS5QgpBACKXEFvU19XgsY6n8T/f/C4SDbVwU1mdSNe4EHLxW7ziWY89dscOANh1TGJybqa4hKyeK41pwKCFjXxYgRUgJIiEB7JpkrAAOgGEBpAMZADkBOAJABQBq210hQbQDFHqCzHtMM9sNneo9664mrlJgtotDoA0bABOJCRLQbuXerqei2KhiIuv+Cas9JDL5bSXrnEF5N0fPCbftGDBncU2IPPvl9VeIh2+WJhgNHosECKAIBJJCBsi8ld6BBsA2MaAz4ADIA0gS9HCdhttJUNIQMjxZQFpAdMT4q3Heqa/YbH87h/PiOYNWQJ4BOB/ILluJlK2YlNmVF0tWr5+Aza9uAFjp08zXjrnKsKymVPMxxcsuLM08Pnx70kfLK4XVH47dpRgfRvAlRJgBbKAYMBDBOhOBvo52rKSRLRKg2PjVwMIALi0B2TNgK+t4IDxjnd4tjz+rq7vt58x/vdU4nkkqBUHBPUOLwoWECKm4GwmjRXPr8av2+/CqCmTbCqddhxHrh0/ZdzH2m/5Xqn8wyMudcbw/4iBXsd26QBKSiSFgrAAW0DGZLnDANst4ANCgK2qUq8NYkqNFrAjiBazW8kMaCMSjouph0D79d9T72m/bDzIcgsfUOAOr3ChJ00cjSHPVfZnv72Dyn7AEyfXIZHMBAnPOWvpLd/rLv/htB95o/o+i/VrDcocIqEiiiUTgaokUDTAeg30WECA4RKsiZUmiz2Xji5hwNZnBrEVglyMcaVtGPOizcsvOqfcewczE4OI6MACd1gBLKWkShB+x84euuv+ZRg3fpzNZLMOCXFFx70/+Wvpvk/+xptQ+oR9bksA4Ugk46WQNo4Luh6w3QfW+RA+s/Vi9gsGKDZoTLT2UVqyVoMRMEGSEi4ICYLNqk4m90d9P9v0w9H3bhqIFKoDR+YOW4BTyQTFG3Z50cOPY1dvv5n2lkallHiq456ffct/4Jwb3emZT9jnn/aRSDuwRcBowFURZSZdYH0e2FCM5omKzCNRWcLMbGFBiPYuCDBHSrsgGBIhOXiciX5T3Oy2564e6AYAbmuSRMPfFBrmAM8D0AohFUshGAAeWLKcc9ks1dbV0tIng0/yn//9fBxy0AX2hUUBq4xDtggoBTgWQAiks8CKHmDjYKQsWTA0W0FkoaBEyAoEIHJLBNZgB4e0kRRWsFZ/lcVwGd2KF2NrGtwGiWbYA8HOPYCW7ATwXAfFUhnPr9loJk2e4A4G8nf8y0XWTP7U/8qu50PIlCSnEO34clTEfzP1QMc2YHMfREKwLTMLAQtFLgiwIQw0HoehpdaKR401z3sGW+ivKET1hsBtnG2a2y7bnmsmtMJQMw54YIcdwByQTSYTvGrNBurPF+SkyY3a6Vt+PSZ98iaZdoTtIQMnSdDlaIWGI4H0RGD5eoit3UBSWJTZCAUPFkAZa22AW0TAv6cOPL3HLtp9VgOhZZZE61JObez/4Z3TTv4ytWIrougQRgB+TVk0MOAHVinFK1evs8lUWhVDcdsj3zzoGEw67J1m4xMhOWkJ7UerI5UAUuOA5euAzVthk9KIkB24UHYAL4gCfRfb7S3ymQqVAjwLCmPAaI8ihtTChHkwWL9rAmXTZ4uDcRuYt2EJJIZxdOjAtYOTigG26zZuEdLL8KzGLQ+j8ZRLrR9akCtAIloZKSWQmgB0rAI2vcgiqyysdeBjlynQN+QG+7/0BBd3g7oUlgBLS/8ONAkiLX6gP2NdqdiznwLR7dFG0TdPGjZH3Y6rq+diqczdfXnJ1q66/Izxjag5pNGW8paEQxG4AqgdC6zpBF581oisknDYsUVqwy57jGqz36UnUOQmSAaIlkLvNdrTxhKtpNFZmsqGLsUWhCklPvzOwfBkEJk307GDwwbghrF1tn8gb3oKBoeNL6+sPfTY9wKSBSNarE4EZOqAzTuBlY9qUe86lrnP9PN5coE5g27HBp4FxQBRO8w+7daWxQrNZMDs0F/cm7hP1BBZW+oE2ZBu+Cb31Cwl0rMWvzlAHjYATx0/wfYPDIre/rxueo8LZA45RJd6GZYFrAWSaaA3Dzy3SIsxrmsDPCH65PHqRnsTt0FyC0RMsbzXoyqa2iRaWKF1jp7EnEz90dyKF8UcFG0ACcdusHp9lzzswZ6ahdcx55bOIY02ltEZk0wjMvhVpiMOmmLWr1/lCFvYMvtdM8ZC1CqEazSsEXAcoOgzP32flTm4dpdsFx3Fc+lOFLkFippfUSlixGdnqfnBcdtutDdwj3wH9yIEW4WiYNUDWXjKhCumyZN7O+0jR63izz17KP15RMl6jdLYnKefKRlurC/31EyePgU8AGECihwUCcbKditVv2MH3G/LKwcuBwBugqTWVwKXCac+OVo2TD7ejs02me2yCUa46OsJke+XcOvBKgsrwVJDDpZtuL5OHOm6eCh9u7mtvMHealYHj+L6VCeG4c6FA2HJDre2tmL06JTtz5fLMxolkBndoMs9LKwluGnGqoesKK9xwnLyaveSnq8yQ0QLA17JIRGxVrmr7622UPo8bzbvI1MGD2wK4boCtVOAUYIxmICBA9bEoh+i/KIJmKVLRnzcdAdTZH/pW6b5rtuiUNWBBfJwUiS4VCrmZ06rTwFJD3q7hZMG73zCyu5HHBN4l7uf2/VtXgwFehklasgRHwBg/opFABY5h6+ZoSfhv9zcuP8bbFvNGNxp4KQIThpw6smC2RIIWemi296GFeZreDDZYUaUrFefBgHjoTA4dWKuBhVdKew3cvsdjukvfVmdE4FLc/apSL1MahFoYRE+f/Bz/MDBZ9fPPqopfez7CzApgd5NjHKeQIKRIbgzyIisuQA/kB/Fg25HfDa0GAH4VaYnVgFpT/ePGluvwEWQcLXYdbdrt67/jpo78LUKuP9c6a022oHPAjM7nO2X0e/LDdmP0YSZBgMDoKCPkYNteDvEBI/PtherBVjMCk0sQcTDdff+AQXwkk7oXNr4iYyXtEZoWX7Cs2uWtcszC5fx4lkKc16LAABZPHFMiCZ2zdfofqZxVyExXXGxK5SHwBFBcN2GM1Qb2tjFHNJoJzNiB7/aIY8tzPv+Br8mGZCU6YSgbmVX3fGEWNV1DnOLwOylhl7LgHs7QjSxxBj8AGU8J5I1ri1g6447yq1gFmhCiJH0WmPM4pFF8x9jXmzMugu7+GeYBgjEGvNrn2YtjhTMhnvmZs7dwZjHV0Xi+s31dZThwKLZMgggm0zLMuxaEa5fdAGdR+t48YnqdVsHtXS2AZhquu69Yyzt6kYn7ow/nGGHwXYe4jfik3jMLPbjor019uWviJo2PPP1pebFz7YBAK9ocfe3jn0N0L7yVZ63xNpx6qRlV+H4ruzLlCNfqd7qfv4D4/iK/XhT8erBv535hcLyUyftT8fiAZX7k++Va77Oqz5a+eXKroD9aqjzFfpE+Xx+vDHm2spk+JecF83MDoCxpVKJksmkLRaLnEqluKocjll+kYh6K4eSMHO2VCrVJ5NJC8AUi0WkUikUiyCgyKlUigDkiai/rQmyuR2GmalYLI4XQriJRKKywBXFIoAUKAWUiWhX1U5ErgYAwJhSCSqZRCcR6b3kyZVKpTpm1qlUajtV7e+NDz+18W8PwCQANb7vlz3P20ZEfUPzxf+PA+CWSiVOpVKb93YoS9WYTCiVSjKZTCoAmyr1V45MNsbMF0J8Xmt9quM491Xuv25sGQDK5fLhzJyPr5D/Ppn47++qBgdBEFzGzGVmHtjLOzb++9P4HcUMYmaXmVcaY3xmDvby3oAxZjkznztUZpVKpanM3MXMRWPMsp6enpoqtqji319i5rIxZkdPT09j5VTbCnUNDvJYY8z3mHntkHp3GGN+x8zHVJUpAUBr/QVjjGbmotb6U1WTrXriIQzDjzDzYDwmt0V93lMOMx8f99ln5lXMnNwfdv6qXZWe50lEO3pgrV0jhNhgra0c+UtEpAG4zPxU9SdqbLSBxANA1tpHABRfstme2bPWvlClUlfWVHhCCBfARgDPxhtObPzuTCHEuwC8S2udIqIfxeBVKCoHwBVCnFhTU7OQmT8EwN+jVBoXkB4zskEQVDaySCLS5XL5UM/D3YCYFpe1yFq7AcAUIcR7hRBnWGtP11p/mohujlk2AfiJtfZzAA4lomu7u7v/ACBfBQx3dnamlVLfRbTlzQdwecxhKuA61tobhRBO/M4h1tovSymvivOY142CmfmoeGZZrfU5+/Geiin4v6N3TM/55//Y2R/5FFPw8zGFXz80Xz6fH2eMWcvMxhjTMaSdk2MuU+EOrLW5ffHixSoWM9Car2Rma4wZ2Lhx+7Qq2aoM8/L4tbUVSq0k3/ffxszPclRxmZkPqhJfCMPwg3vq1FdVlwsAxphvVj2/uup5BeCr48e9xpil8e9SuVw+lKKZL15PgGdUscsv9fX11W/fvn3s1q1bRzPz6C1btoxiZqcqv4pYe3BVPCCDhULh4wMDA7MGBwdnDwwMnDg4WJrd3V2YVFEuKgB3dHQ4xpjn4/d+sreOGWNWMLM2xjw1pJ2TKuLAGPOrCps1xvymip1X2jTQ2dk7tVJmEASzqsTN6RXwYhCcKA+fUDUOX9kjWiKQjDG3xc92FQqFiZU++b7/1pgtW2PMUytWsMvMcvHiyILwff9IZi7F736v6/nns8zcGf9/91CW/3oAfETcccvMgTGmqLUpGWNKJpJnZWaeMVTeBUEE8D5kKTPzFVWD9HcAM/OPmFn6vt9ULpc/wsxnaWMW7hb8xny9mopiCu6LqWRuPLB9cfafx3mu3ANw59Sqvl4Q96/IzFMq8rFas2bmXDzw9qW6QyQnmflgY7jAzBwac0MFGGN4WVynDoLg3UOp1xizKH7emc/nx8Vy/bwqim/+Z0DebxkcBIFw3ejYe2vtDiFEV5UspeiU1mgnUHWK5TSstRrAr4UQA/F7GoDSWj8WN3qvDgZrrRBCWCHEB5RS5wHRwSzW2p3W2j9u2aKu4Zc6KCofkYSUcrRS6hlmbrbWLhRCnKu1XhsFryJMPc+zVVxhIN4j5QKYQkSbmNljZgNAEFHg+/5U13Xr4rb17NEdyMba7hpjzA2AuEwA5+Xz+WuNMbOllCfGWW9wXXd5BSgiMsx8PoCT4+MrrshkMttX3323J/987S/tSV85TwhxHEn5rd7e3vsBDLymxybug0V/Zv9lsP6veAb27q+NGMvgF+K6bqwCYEGFGxhjvlE9o4fI4AoFX1S5H4bhv8WaKTPz+phaChUWHVPfOGbuj58tz+d5XHX7+vr66o0xD/IelnTskDZUtPEaY8zmuJz74r4YY3h9d3d3rsp5QoVCYRIzdzMzGx0+wszUffnESYUrkvMAIBjYcQIz66gs/s5rzqorA1QlI8KYlVEsn14iP/eiZF0ZN7Cfma9j5lZjzDXMPK9yhWH4keq6VqxY4TLzcxGXMzdWyUKKzRRm5rLW+j+qPUNVAPfE7bwwvpeI/55eZc6FxpiBnp6eKdXt1Vp/ukp8bDXGXM/MXzLG/MAYs3EvSpIY6giJy5lbVY5mZg7D8LShzhJjzK3MbNmYwPfzRwOA/+XE9831jh780pi3RnmCX1QmpO/7b31NQa4auLdVNfiSarn3chTs++E1/Mrpgep3YoC3xs9urqJq0dHR4TDzPVUD/Z/xBKvYuFOstZVnX6qSkRUAP1GtYReLxSl7mSSnGWP+ureGGmOe1lqf9XJepgp1GmMeqXrv1qFyV2v9qSonwvceBZLBF71b+Vpi/g4F+ttOyf+ic8YAc4Mxuj/O+gQzJ/bXNt4fGVzh9euNMWcBUFLKx+J7LxeAj70z5hZjaBUAa4yJPusqJaJzmqWVEtJau7EicgFgxowZ2vf9zxJRHRGtwu5dYqBjjjkmZObTjTGnITptI6jYsHG+7jAMzwCky6wfr7Ql9iBJIvotM28OjJkqmEvJZLJr9wKuKI8goj8B+JPv+0dL1z1EAhljUJASa5YtW/bUnDlz9FBP1t8tBiPiUql0thDiBEDaUil/zxBdAcy8LTBmrgSMlPKO485pZL/UebOVfIRgOpJL9ue+ST6TI+oKguKpWsuDpJRWSukSUflN46tuaYGofOz3H+3UPzMIzCy5Zf8ibdXi6dUGD5ijPgYX4D36Enpo9/2WFvGvCmGpatNhf/zXzJysYk1JZs5U243V8qizszNdNVhyX3VVtaVSRq7qvUTl2V7kIzFzKn7mMXO2Ip/3FU2t6nOlTGLmVEtLy0tYZBV7z1bXFztYVMteQIrrd6tNRG6C5PPhdJ2JCdwCUZloVeMh8UbFMCsykJnfXpF3WuszmXnq6tWrvSDQlzFzxQZ0tNZfrEwArfVZvq+bK67P6hnd1+Id1HsFpqLqs90VjTUMw1PDMDy9u5tzzJwOAv1539dnVvnCL+nu5lysKJ7t+/7ctrY2ycw5rfVlQRAc95L2x+UPtuDIwRaMqdyr0sY/GtunXj6fHx8EwXFBEJzU19dXx8yHM/PZYRieHsvIdzNzY9yOE5h5WhiG74/r+6DW+jOVCfF6sdvXg/QzAOor5Ychb9daH7Z1q0PGmLGxLxrlsp5lmQ/TWp8Ud7CLWR/CzA27O9wetc+j4OqEQxdG/BrVM9hl5kal1F9GjUIIwHOkbJQSDQBsEATHE8kZNTX65KhMGh1Y29nc3GyIaKBY9Nfl8/mVsT3KcfkU29rzicVHAGBJVCcBgFJqUqyX2HQ6vRMQxwoh3lpbW9trjHlHPh88TUQ1a9ascQDUlMt6OjMrx3Fe0NpeyMwDcdsnxjqJ/5L6h7DrYZd6e3trC4XChCi8F8wqlcJTV/Nqj5lFPp8/Ne/7b4ujU4cyc025XD4spq4Z5XL5w3tjmVvPR2r9OUjsjWOUSqVpYRh+jJkzq1ev9kql0rRSqTSNmWW5XD64r6+vrlJHb+8etyQAbN/eN21fLHrF55Dh8+EMrc/3/aPCMPzgjh2ciernqVWaeE5r3ez7/pFR/4uNAwOF0ysRrSAI3lnhLL7PR8a+68ybMrj/Ri6H+f+p3tdLGaOh8dKhCtVQB8nQvEPstMoJPK+4smOoVvtyWu7Lrq7Yd33iFeob2kc5VBF7pf6+lun/AU4PPtp/GmHKAAAAAElFTkSuQmCC"

HTML_TEMPLATE = """<!DOCTYPE html>
<html lang="id" class="dark">
<head>
  <meta charset="UTF-8">
  <meta name="viewport" content="width=device-width, initial-scale=1.0">
  <title>FERNOVA SYSTEM — Otomatisasi POS, Frozen & Rekap Bulanan</title>
  <script src="https://cdn.tailwindcss.com"></script>
  <link href="https://fonts.googleapis.com/css2?family=Plus+Jakarta+Sans:wght@400;500;600;700;800;900&display=swap" rel="stylesheet">
  <style>
    body { font-family: 'Plus Jakarta Sans', sans-serif; }
    .bg-fern-gradient {
      background: linear-gradient(135deg, #0052D4 0%, #4364F7 50%, #00D2FF 100%);
    }
    .bg-fern-orange {
      background: linear-gradient(135deg, #FF7A00 0%, #FF5E36 50%, #EA580C 100%);
    }
    .border-glow-dark {
      box-shadow: 0 0 35px -5px rgba(0, 82, 212, 0.2), 0 0 20px -5px rgba(255, 94, 54, 0.15);
    }
    /* Custom Scrollbar for Dark Theme */
    ::-webkit-scrollbar { width: 8px; height: 8px; }
    ::-webkit-scrollbar-track { background: #060A14; }
    ::-webkit-scrollbar-thumb { background: #1E293B; border-radius: 4px; }
    ::-webkit-scrollbar-thumb:hover { background: #334155; }
  </style>
</head>
<body class="bg-[#060A14] text-slate-100 min-h-screen relative overflow-x-hidden">

  <!-- Ambient Glow Effects (Electric Blue & Sunset Orange) -->
  <div class="fixed top-0 right-0 w-[500px] h-[500px] bg-gradient-to-b from-[#0052D4]/15 to-transparent rounded-full blur-3xl pointer-events-none -z-10"></div>
  <div class="fixed bottom-0 left-0 w-[500px] h-[500px] bg-gradient-to-t from-[#FF5E36]/10 to-transparent rounded-full blur-3xl pointer-events-none -z-10"></div>
  <div class="fixed top-1/2 left-1/2 -translate-x-1/2 -translate-y-1/2 w-[700px] h-[700px] bg-gradient-to-r from-blue-900/5 via-cyan-500/5 to-transparent rounded-full blur-3xl pointer-events-none -z-10"></div>

  <!-- Top Accent Bar: Electric Blue via Cyan to Fiery Orange -->
  <div class="h-1 w-full bg-gradient-to-r from-[#0052D4] via-[#00D2FF] via-[#FFB703] to-[#FF5E36] shadow-sm"></div>

  <header class="bg-[#080E1C]/85 backdrop-blur-md border-b border-slate-800 sticky top-0 z-30 shadow-lg shadow-black/40">
    <div class="max-w-6xl mx-auto px-4 py-3 flex items-center justify-between">
      <div class="flex items-center space-x-3.5">
        <div class="h-12 flex items-center">
          <img src="{{ logo_uri }}" alt="FERNOVA Logo" class="h-11 w-auto object-contain hover:scale-105 transition-transform drop-shadow-[0_0_12px_rgba(0,210,255,0.3)]">
        </div>
        <div>
          <div class="flex items-center space-x-2">
            <span class="font-black text-xl text-white tracking-wider leading-none">FERNOVA</span>
            <span class="px-2 py-0.5 text-[9px] font-black bg-gradient-to-r from-[#0052D4] to-[#00D2FF] text-white rounded uppercase tracking-widest shadow-sm">SYSTEM v2.5</span>
          </div>
          <p class="text-[10px] font-extrabold tracking-widest text-[#FF7A00] mt-0.5 uppercase">IDEAS • CRAFT • EVOLVE</p>
        </div>
      </div>
      <div class="flex items-center space-x-2">
        <span class="inline-flex items-center px-3 py-1 rounded-full text-xs font-bold bg-[#0C1B33] text-[#38BDF8] border border-cyan-500/30 shadow-sm">
          <span class="mr-1.5 text-sm">❄️</span> Sistem Frozen Aktif
        </span>
        <span class="inline-flex items-center px-3 py-1 rounded-full text-xs font-bold bg-[#0B251F] text-emerald-400 border border-emerald-500/30 shadow-sm">
          <span class="w-2 h-2 mr-1.5 bg-emerald-400 rounded-full animate-pulse"></span>
          Google Sheets Ready
        </span>
      </div>
    </div>
  </header>

  <main class="max-w-6xl mx-auto px-4 py-8 space-y-8">
    
    <div class="bg-[#0B132B]/80 backdrop-blur-md rounded-3xl border border-slate-800/90 p-6 md:p-9 shadow-2xl border-glow-dark relative overflow-hidden">
      <!-- Glow Orbs inside card -->
      <div class="absolute -top-16 -right-16 w-56 h-56 bg-gradient-to-bl from-blue-500/10 via-cyan-400/10 to-transparent rounded-full blur-2xl pointer-events-none"></div>
      <div class="absolute -bottom-16 -left-16 w-56 h-56 bg-gradient-to-tr from-orange-500/10 via-amber-400/10 to-transparent rounded-full blur-2xl pointer-events-none"></div>

      <div class="max-w-xl mx-auto text-center space-y-2 mb-7 relative z-10">
        <div class="inline-flex items-center space-x-1.5 px-3 py-1 rounded-full bg-slate-900 border border-slate-800 text-[11px] font-bold text-slate-300 mb-1">
          <span class="text-[#FF7A00]">✦</span>
          <span>ENTERPRISE POS RECONCILIATION</span>
        </div>
        <h2 class="text-3xl font-black text-white tracking-tight">Olah & Rekap Transaksi POS</h2>
        <p class="text-sm text-slate-400 leading-relaxed">Upload file riwayat transaksi POS (.xlsx) Depok & Kelapa Gading untuk dikonversi otomatis ke format master laporan lengkap dengan rumus.</p>
      </div>

      <!-- Banner Sistem Frozen Kelapa Gading FERNOVA -->
      <div class="max-w-xl mx-auto mb-6 p-4 rounded-2xl bg-gradient-to-r from-[#0C1B38]/90 via-[#0E172A]/80 to-[#23171B]/50 border border-blue-500/30 shadow-lg flex items-start space-x-3.5 text-left relative z-10">
        <div class="w-10 h-10 rounded-xl bg-gradient-to-br from-[#0052D4] to-[#00D2FF] text-white flex items-center justify-center text-xl shadow-lg shadow-blue-500/30 shrink-0">
          ❄️
        </div>
        <div class="text-xs text-slate-300 leading-relaxed">
          <span class="font-black text-white block text-sm mb-0.5 flex items-center">
            <span>FERNOVA Frozen & Branch Intelligence Engine</span>
            <span class="ml-2 text-[10px] px-1.5 py-0.2 bg-orange-950/80 text-[#FF7A00] border border-orange-500/40 font-bold rounded">Auto-Match</span>
          </span>
          Sistem secara cerdas memeriksa seluruh produk berawalan <strong>Frozen</strong> atau transaksi <strong>Kelapa Gading</strong>, mencocokkan total bruto per faktur ke buku besar <em>Report Penjualan Frozen</em> (Nov & Okt) untuk memetakan nama cabang NAV asli (seperti <em>NAV Blok M, NAV Citraland, NAV Artha Gading, NAV Buah Batu Bandung</em>, dll). Transaksi Kelapa Gading ditaruh rapi di bawah dengan 3 baris pemisah kosong.
        </div>
      </div>

      <form id="uploadForm" class="max-w-xl mx-auto space-y-5 relative z-10">
        <div id="dropZone" class="border-2 border-dashed border-blue-500/30 hover:border-[#FF7A00] bg-[#070D1D]/70 hover:bg-[#0C152B]/90 rounded-2xl p-8 text-center transition-all cursor-pointer group shadow-inner">
          <input type="file" id="fileInput" name="file" accept=".xlsx" multiple class="hidden">
          <div class="w-16 h-16 bg-gradient-to-tr from-[#0052D4] via-[#4364F7] to-[#00D2FF] text-white rounded-2xl flex items-center justify-center mx-auto mb-3.5 shadow-lg shadow-blue-500/30 group-hover:scale-105 transition-transform">
            <svg class="w-8 h-8" fill="none" stroke="currentColor" viewBox="0 0 24 24">
              <path stroke-linecap="round" stroke-linejoin="round" stroke-width="2.3" d="M7 16a4 4 0 01-.88-7.903A5 5 0 1115.9 6L16 6a5 5 0 011 9.9M15 13l-3-3m0 0l-3 3m3-3v12" />
            </svg>
          </div>
          <p id="fileNameDisplay" class="font-extrabold text-white text-base group-hover:text-[#38BDF8] transition-colors">Klik untuk memilih file Excel atau tarik ke sini</p>
          <p class="text-xs text-slate-400 mt-1">Bisa pilih file POS Depok + Kelapa Gading sekaligus (.xlsx)</p>
        </div>

        <div>
          <label class="block text-xs font-bold text-slate-300 mb-1.5">Target Nama Sheet di Master Spreadsheet</label>
          <select id="sheetName" name="sheet_name" class="w-full bg-[#080E1C] border border-slate-700 rounded-xl px-3.5 py-3 text-sm font-semibold text-white focus:outline-none focus:ring-2 focus:ring-[#0052D4]">
            <option value="Nov" selected>Nov (November)</option>
            <option value="Okt">Okt (Oktober)</option>
            <option value="Des">Des (Desember)</option>
            <option value="Jan">Jan (Januari)</option>
            <option value="Feb">Feb (Februari)</option>
            <option value="Mar">Mar (Maret)</option>
            <option value="April">April</option>
            <option value="Mei">Mei</option>
            <option value="Juni">Juni</option>
            <option value="Juli">Juli</option>
            <option value="Agust">Agust (Agustus)</option>
            <option value="Sept">Sept (September)</option>
          </select>
          <p class="text-[11px] text-slate-400 mt-1">Diskon, pajak, dan rekening bank dihitung otomatis berdasarkan jenis transaksi dan outlet.</p>
        </div>

        <button type="submit" id="btnProses" class="w-full bg-gradient-to-r from-[#0052D4] via-[#2563EB] to-[#00D2FF] hover:from-[#0041A8] hover:to-[#00B4D8] text-white font-extrabold py-3.5 px-6 rounded-xl shadow-lg shadow-blue-500/30 transition-all transform hover:-translate-y-0.5 flex items-center justify-center space-x-2">
          <span>Olah Data & Buat Rumus Otomatis</span>
          <span class="text-orange-300">✦</span>
        </button>
      </form>
    </div>

    <div id="loadingState" class="hidden text-center py-12">
      <div class="inline-block animate-spin rounded-full h-12 w-12 border-4 border-[#00D2FF] border-t-transparent shadow-lg shadow-cyan-500/20"></div>
      <p class="mt-4 text-sm font-bold text-slate-200">Sedang memproses formula & mencocokkan data Frozen...</p>
    </div>

    <div id="resultSection" class="hidden space-y-6">
      
      <!-- 5 Metric Cards Gelap -->
      <div class="grid grid-cols-2 lg:grid-cols-5 gap-4">
        <div class="bg-[#0B132B]/80 backdrop-blur-sm p-5 rounded-2xl border border-slate-800 shadow-lg">
          <p class="text-xs font-bold text-slate-400">Total Transaksi</p>
          <p id="statStruk" class="text-2xl font-black text-white mt-1">0</p>
          <span class="text-[11px] text-slate-500">Total struk gabungan</span>
        </div>
        <div class="bg-[#08152E]/90 p-5 rounded-2xl border border-blue-900/60 shadow-lg">
          <p class="text-xs font-bold text-[#38BDF8]">Transaksi Depok</p>
          <p id="statDepok" class="text-2xl font-black text-[#38BDF8] mt-1">0</p>
          <span class="text-[11px] text-slate-500">Reguler / Atas</span>
        </div>
        <div class="bg-gradient-to-br from-[#07243D]/90 to-[#1C162E]/90 p-5 rounded-2xl border border-cyan-500/40 shadow-lg">
          <p class="text-xs font-bold text-[#00D2FF] flex items-center"><span class="mr-1">❄️</span> Frozen KG</p>
          <p id="statFrozen" class="text-2xl font-black text-[#00D2FF] mt-1">0</p>
          <span id="statFrozenGross" class="text-[11px] text-[#FF7A00] font-black">Rp 0</span>
        </div>
        <div class="bg-[#1C111E]/90 p-5 rounded-2xl border border-orange-900/50 shadow-lg">
          <p class="text-xs font-bold text-[#FF5E36]">Gross Sales</p>
          <p id="statGross" class="text-2xl font-black text-[#FF5E36] mt-1">Rp 0</p>
          <span class="text-[11px] text-slate-500">Baris 5 Rumus =SUM</span>
        </div>
        <div class="bg-[#0A1F1B]/90 p-5 rounded-2xl border border-emerald-900/50 shadow-lg">
          <p class="text-xs font-bold text-emerald-400">Net Sales</p>
          <p id="statNet" class="text-2xl font-black text-emerald-400 mt-1">Rp 0</p>
          <span class="text-[11px] text-slate-500">Setelah diskon & pajak</span>
        </div>
      </div>

      <!-- Action Hero Card (Deep Midnight dengan Cyan & Orange Glow) -->
      <div class="bg-gradient-to-r from-[#070E20] via-[#0B1736] to-[#121C3D] text-white rounded-3xl p-6 md:p-8 shadow-2xl border border-blue-900/70 relative overflow-hidden">
        <!-- Glow Orbs -->
        <div class="absolute -right-10 -top-10 w-48 h-48 bg-[#00D2FF]/20 rounded-full blur-3xl pointer-events-none"></div>
        <div class="absolute right-40 -bottom-10 w-48 h-48 bg-[#FF5E36]/20 rounded-full blur-3xl pointer-events-none"></div>

        <div class="flex flex-col md:flex-row items-center justify-between gap-6 relative z-10">
          <div class="space-y-1.5 text-center md:text-left">
            <div class="inline-flex items-center space-x-1.5 px-2.5 py-0.5 rounded-full bg-blue-500/20 text-[#00D2FF] text-[11px] font-bold border border-blue-400/30">
              <span>✦</span>
              <span>FERNOVA FORMULA ENGINE</span>
            </div>
            <h3 class="text-2xl font-black tracking-tight text-white">Hasil Rekap Siap dengan Formula Presisi!</h3>
            <p class="text-xs text-slate-300 max-w-xl leading-relaxed">Seluruh formula Gross Sales (=SUM), Diskon outlet, Pajak PB1, Penjualan Bersih, dan alokasi rekening multi-bank telah dihitung otomatis.</p>
          </div>
          <div class="flex flex-col sm:flex-row items-center gap-3 w-full md:w-auto shrink-0">
            <a id="btnDownload" href="#" class="w-full sm:w-auto text-center bg-slate-800/90 hover:bg-slate-700 text-white font-extrabold px-6 py-3.5 rounded-xl shadow transition flex items-center justify-center space-x-2 border border-slate-700">
              <svg class="w-5 h-5 text-[#38BDF8]" fill="none" stroke="currentColor" viewBox="0 0 24 24">
                <path stroke-linecap="round" stroke-linejoin="round" stroke-width="2.3" d="M4 16v1a3 3 0 003 3h10a3 3 0 003-3v-1m-4-4l-4 4m0 0l-4-4m4 4V4"/>
              </svg>
              <span>Download Excel (.xlsx)</span>
            </a>
            <button id="btnOpenSyncModal" class="w-full sm:w-auto text-center bg-gradient-to-r from-[#FF7A00] via-[#FF5E36] to-[#EA580C] hover:from-[#E66900] hover:to-[#C2410C] text-white font-extrabold px-6 py-3.5 rounded-xl shadow-lg shadow-orange-500/30 transition flex items-center justify-center space-x-2 transform hover:-translate-y-0.5">
              <svg class="w-5 h-5" fill="none" stroke="currentColor" viewBox="0 0 24 24">
                <path stroke-linecap="round" stroke-linejoin="round" stroke-width="2.3" d="M7 16a4 4 0 01-.88-7.903A5 5 0 1115.9 6L16 6a5 5 0 011 9.9M9 19l3 3m0 0l3-3m-3 3V10"/>
              </svg>
              <span>Kirim ke Google Sheets</span>
            </button>
          </div>
        </div>
      </div>

      <!-- Preview Data Table Tema Gelap -->
      <div class="bg-[#0B132B]/90 backdrop-blur-sm rounded-3xl border border-slate-800 overflow-hidden shadow-2xl">
        <div class="px-6 py-4.5 border-b border-slate-800 flex items-center justify-between bg-[#080E1C]/80">
          <div>
            <h4 class="font-extrabold text-white text-base">Preview Data Hasil Rekap</h4>
            <p class="text-xs text-slate-400">Menampilkan sampel baris dari Depok dan Kelapa Gading (Frozen)</p>
          </div>
          <span class="text-xs px-3 py-1 bg-[#0D1B36] font-bold rounded-full text-[#38BDF8] border border-blue-900/60 shadow-sm">Urut Kronologis Ascending</span>
        </div>
        <div class="overflow-x-auto">
          <table class="w-full text-left text-xs border-collapse">
            <thead class="bg-[#050A16] text-slate-200 font-bold border-b border-slate-800">
              <tr>
                <th class="p-3">Faktur</th>
                <th class="p-3">Tanggal</th>
                <th class="p-3">Outlet</th>
                <th class="p-3">Customer</th>
                <th class="p-3">Produk</th>
                <th class="p-3 text-right">Qty</th>
                <th class="p-3 text-right">Harga Satuan</th>
                <th class="p-3 text-right">Formula Harga</th>
                <th class="p-3 text-right">Gross Sales</th>
                <th class="p-3 text-right">Disc</th>
                <th class="p-3 text-right">Tax</th>
                <th class="p-3 text-right">Net Sales</th>
                <th class="p-3 text-center">Rekening</th>
              </tr>
            </thead>
            <tbody id="previewTableBody" class="divide-y divide-slate-800/80 text-slate-300">
            </tbody>
          </table>
        </div>
      </div>

    </div>

    <!-- Modal Sinkronisasi Google Sheets Tema Gelap -->
    <div id="syncModal" class="hidden fixed inset-0 bg-black/75 backdrop-blur-sm z-50 flex items-center justify-center p-4">
      <div class="bg-[#0B132B] rounded-3xl max-w-lg w-full p-6 md:p-7 shadow-2xl space-y-4 border border-slate-700">
        <div class="flex items-center justify-between border-b border-slate-800 pb-3">
          <div class="flex items-center space-x-2">
            <span class="text-[#FF7A00] font-bold text-lg">✦</span>
            <h3 class="font-black text-lg text-white">Kirim Otomatis ke Google Sheets</h3>
          </div>
          <button id="btnCloseModal" class="text-slate-400 hover:text-white text-xl font-bold">&times;</button>
        </div>
        
        <p class="text-xs text-slate-400 leading-relaxed">
          Seluruh data transaksi dan formula akan langsung diisikan ke tab Google Spreadsheet yang dipilih via Webhook resmi FERNOVA.
        </p>

        <div class="space-y-3">
          <div>
            <label class="block text-xs font-bold text-slate-300 mb-1.5">Webhook URL Google Apps Script:</label>
            <input type="text" id="webhookUrl" value="https://script.google.com/macros/s/AKfycbznS-ya3TvKPVfYJsXKNEp8FtdR9MpxbjO7K-DqXoPTv9modtgxeeutgwd_PTFke5puFA/exec" class="w-full text-xs p-3 bg-[#060A14] border border-slate-700 rounded-xl focus:ring-2 focus:ring-[#00D2FF] font-mono text-slate-200 font-medium">
            <span class="inline-flex items-center mt-1.5 text-[11px] text-emerald-400 font-bold">
              <svg class="w-3.5 h-3.5 mr-1" fill="none" stroke="currentColor" viewBox="0 0 24 24"><path stroke-linecap="round" stroke-linejoin="round" stroke-width="2.5" d="M5 13l4 4L19 7"/></svg>
              URL Resmi Apps Script Terpasang (Siap Kirim)
            </span>
          </div>
        </div>

        <div class="flex justify-end space-x-2 pt-2">
          <button id="btnCancelModal" class="px-4 py-2 text-xs font-bold text-slate-400 hover:bg-slate-800 rounded-xl">Batal</button>
          <button id="btnExecuteSync" class="px-5 py-2.5 text-xs font-extrabold bg-gradient-to-r from-[#FF7A00] to-[#EA580C] hover:from-[#E66900] hover:to-[#C2410C] text-white rounded-xl shadow-lg shadow-orange-500/25 flex items-center space-x-1.5 transform hover:-translate-y-0.5">
            <span id="btnSyncText">Kirim Sekarang</span>
            <span>✦</span>
          </button>
        </div>
      </div>
    </div>

    <!-- Footer FERNOVA Gelap -->
    <footer class="pt-10 pb-14 text-center text-xs text-slate-500 border-t border-slate-800/80 mt-14 space-y-2">
      <div class="flex items-center justify-center space-x-2">
        <span class="w-2 h-2 rounded-full bg-[#00D2FF] animate-pulse"></span>
        <span class="font-black text-white tracking-wider text-sm">FERNOVA</span>
        <span class="text-[#FF7A00] font-bold">✦</span>
        <span class="text-slate-400 font-medium tracking-wide">POS & Financial Automation System</span>
      </div>
      <p class="text-[11px] font-extrabold text-[#FF7A00] tracking-widest uppercase">IDEAS • CRAFT • EVOLVE</p>
      <p class="text-[10px] text-slate-600">© 2026 FERNOVA System. Developed for WDF Financial & POS Automation.</p>
    </footer>

  </main>

  <script>
    const dropZone = document.getElementById('dropZone');
    const fileInput = document.getElementById('fileInput');
    const fileNameDisplay = document.getElementById('fileNameDisplay');
    const uploadForm = document.getElementById('uploadForm');
    const loadingState = document.getElementById('loadingState');
    const resultSection = document.getElementById('resultSection');

    function updateFileNames(files) {
      if (files.length === 1) {
        fileNameDisplay.textContent = files[0].name;
      } else if (files.length > 1) {
        fileNameDisplay.textContent = `${files.length} file dipilih: ` + Array.from(files).map(f => f.name).join(', ');
      }
    }

    dropZone.addEventListener('click', () => fileInput.click());
    dropZone.addEventListener('dragover', (e) => { e.preventDefault(); dropZone.classList.add('bg-blue-900/30'); });
    dropZone.addEventListener('dragleave', () => dropZone.classList.remove('bg-blue-900/30'));
    dropZone.addEventListener('drop', (e) => {
      e.preventDefault();
      dropZone.classList.remove('bg-blue-900/30');
      if (e.dataTransfer.files.length > 0) {
        fileInput.files = e.dataTransfer.files;
        updateFileNames(e.dataTransfer.files);
      }
    });

    fileInput.addEventListener('change', () => {
      if (fileInput.files.length > 0) {
        updateFileNames(fileInput.files);
      }
    });

    uploadForm.addEventListener('submit', async (e) => {
      e.preventDefault();
      if (!fileInput.files.length) {
        alert('Silakan pilih minimal satu file Excel!');
        return;
      }

      const formData = new FormData();
      for (let i = 0; i < fileInput.files.length; i++) {
        formData.append('file', fileInput.files[i]);
      }
      formData.append('sheet_name', document.getElementById('sheetName').value);

      loadingState.classList.remove('hidden');
      resultSection.classList.add('hidden');

      try {
        const resp = await fetch('/api/process', {
          method: 'POST',
          body: formData
        });
        
        const text = await resp.text();
        let data;
        try {
          data = JSON.parse(text);
        } catch (jsonErr) {
          throw new Error('Server mengembalikan respon tidak valid (Status ' + resp.status + ')');
        }

        loadingState.classList.add('hidden');

        if (!resp.ok) {
          alert('Error: ' + (data.error || 'Gagal memproses file'));
          return;
        }

        document.getElementById('statStruk').textContent = data.summary.total_struk.toLocaleString();
        if (document.getElementById('statDepok')) {
          document.getElementById('statDepok').textContent = (data.summary.total_depok || 0).toLocaleString();
        }
        if (document.getElementById('statFrozen')) {
          document.getElementById('statFrozen').textContent = (data.summary.total_frozen || 0).toLocaleString();
        }
        if (document.getElementById('statFrozenGross')) {
          document.getElementById('statFrozenGross').textContent = 'Rp ' + (data.summary.total_frozen_gross || 0).toLocaleString();
        }
        document.getElementById('statGross').textContent = 'Rp ' + data.summary.total_gross.toLocaleString();
        document.getElementById('statNet').textContent = 'Rp ' + data.summary.total_net.toLocaleString();
        document.getElementById('btnDownload').href = data.download_param || data.download_url;

        const tbody = document.getElementById('previewTableBody');
        tbody.innerHTML = '';
        data.preview_rows.forEach(row => {
          const tr = document.createElement('tr');
          if (row.is_divider) {
            tr.className = 'bg-gradient-to-r from-[#040812] via-[#0C1B3E] to-[#040812] text-cyan-300 font-bold text-center border-y-2 border-[#FF5E36]';
            tr.innerHTML = `<td colspan="13" class="py-2.5 text-xs tracking-wider uppercase"><span class="text-[#FF7A00] mr-2">✦</span>${row.title}<span class="text-[#FF7A00] ml-2">✦</span></td>`;
          } else {
            tr.className = row.is_first_in_struk ? (row.is_frozen ? 'bg-cyan-950/30 font-medium' : 'bg-blue-950/25 font-medium') : 'hover:bg-slate-800/40';
            let custBadge = '';
            if (row.is_frozen || row.customer.startsWith('NAV') && row.customer !== 'NAV Depok') {
              custBadge = `<span class="inline-flex items-center px-2 py-0.5 rounded text-[11px] font-extrabold bg-cyan-950/80 text-cyan-300 border border-cyan-500/40 shadow-sm"><span class="mr-1">❄️</span>${row.customer}</span>`;
            } else if (row.customer === 'NAV Depok') {
              custBadge = `<span class="px-2 py-0.5 rounded text-[11px] font-bold bg-blue-950/80 text-blue-300 border border-blue-600/30">${row.customer}</span>`;
            } else if (row.customer === 'CASH') {
              custBadge = `<span class="px-2 py-0.5 rounded text-[11px] font-bold bg-emerald-950/80 text-emerald-300 border border-emerald-600/30">${row.customer}</span>`;
            } else {
              custBadge = `<span class="px-2 py-0.5 rounded text-[11px] font-bold bg-slate-800 text-slate-300 border border-slate-700">${row.customer}</span>`;
            }

            tr.innerHTML = `
              <td class="p-3 font-mono text-xs text-slate-300">${row.struk}</td>
              <td class="p-3 whitespace-nowrap text-slate-300">${row.tanggal}</td>
              <td class="p-3 whitespace-nowrap text-slate-300">${row.outlet}</td>
              <td class="p-3 whitespace-nowrap">${custBadge}</td>
              <td class="p-3 text-slate-200">${row.produk}</td>
              <td class="p-3 text-right font-medium text-slate-200">${row.qty}</td>
              <td class="p-3 text-right font-medium text-slate-200">${row.harga_satuan.toLocaleString()}</td>
              <td class="p-3 text-right font-mono text-slate-400">${row.formula_harga}</td>
              <td class="p-3 text-right font-mono font-semibold text-slate-100">${row.formula_gross || '-'}</td>
              <td class="p-3 text-right font-mono text-slate-400">${row.formula_disc || '-'}</td>
              <td class="p-3 text-right font-mono text-slate-400">${row.formula_tax || '-'}</td>
              <td class="p-3 text-right font-mono font-bold text-[#38BDF8]">${row.formula_net || '-'}</td>
              <td class="p-3 text-center text-xs font-bold text-slate-300">${row.rekening || '-'}</td>
            `;
          }
          tbody.appendChild(tr);
        });

        resultSection.classList.remove('hidden');
        window.currentProcessedData = data;

      } catch (err) {
        loadingState.classList.add('hidden');
        alert('Terjadi kesalahan saat mengolah file: ' + err.message);
      }
    });

    const syncModal = document.getElementById('syncModal');
    document.getElementById('btnOpenSyncModal').addEventListener('click', () => syncModal.classList.remove('hidden'));
    document.getElementById('btnCloseModal').addEventListener('click', () => syncModal.classList.add('hidden'));
    document.getElementById('btnCancelModal').addEventListener('click', () => syncModal.classList.add('hidden'));

    document.getElementById('btnExecuteSync').addEventListener('click', async () => {
      let url = document.getElementById('webhookUrl').value.trim();
      const defaultWebhook = 'https://script.google.com/macros/s/AKfycbznS-ya3TvKPVfYJsXKNEp8FtdR9MpxbjO7K-DqXoPTv9modtgxeeutgwd_PTFke5puFA/exec';
      
      // Deteksi jika pengguna memasukkan link docs.google.com/spreadsheets
      if (!url || url.includes('docs.google.com/spreadsheets')) {
        url = defaultWebhook;
        document.getElementById('webhookUrl').value = url;
      }

      if (!window.currentProcessedData) {
        alert('Belum ada data yang diproses.');
        return;
      }

      const btn = document.getElementById('btnExecuteSync');
      const btnText = document.getElementById('btnSyncText');
      btn.disabled = true;
      btnText.textContent = 'Sedang Mengirim ke Google Spreadsheet...';

      try {
        const resp = await fetch('/api/sync-google-sheets', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({
            webhook_url: url,
            batch_id: window.currentProcessedData.batch_id,
            sheet_name: window.currentProcessedData.sheet_name,
            rows: window.currentProcessedData.rows
          })
        });
        const res = await resp.json();
        btn.disabled = false;
        btnText.textContent = 'Kirim Sekarang';

        if (resp.ok && res.status === 'success') {
          alert('FERNOVA SYSTEM: Berhasil! Seluruh data transaksi dan rumusnya sudah otomatis masuk ke Google Spreadsheet Anda!');
          syncModal.classList.add('hidden');
        } else {
          alert('Gagal mengirim ke Google Sheets: ' + (res.message || res.error || 'Unknown error'));
        }
      } catch (e) {
        btn.disabled = false;
        btnText.textContent = 'Kirim Sekarang';
        alert('Error sinkronisasi: ' + e.message);
      }
    });
  </script>
</body>
</html>"""

def extract_sort_key(struk, orders):
    items = orders.get(struk, [])
    if not items:
        return (9999, 12, 31, 23, 59, 59, '')
    first_item = items[0]
    tgl_val = first_item.get("tanggal", "")
    jam_val = first_item.get("jam", "")

    year, month, day = 9999, 12, 31
    if isinstance(tgl_val, (datetime.date, datetime.datetime)):
        year, month, day = tgl_val.year, tgl_val.month, tgl_val.day
    elif isinstance(tgl_val, str):
        tgl_str = tgl_val.strip()
        m_dmy = re.match(r"^(\d{1,2})[-/](\d{1,2})[-/](\d{4})$", tgl_str)
        if m_dmy:
            day = int(m_dmy.group(1))
            month = int(m_dmy.group(2))
            year = int(m_dmy.group(3))
        else:
            m_ymd = re.match(r"^(\d{4})[-/](\d{1,2})[-/](\d{1,2})$", tgl_str)
            if m_ymd:
                year = int(m_ymd.group(1))
                month = int(m_ymd.group(2))
                day = int(m_ymd.group(3))

    hour, minute, second = 0, 0, 0
    if isinstance(jam_val, (datetime.time, datetime.datetime)):
        hour, minute, second = jam_val.hour, jam_val.minute, jam_val.second
    elif isinstance(jam_val, str):
        jam_str = jam_val.strip()
        m_time = re.match(r"^(\d{1,2}):(\d{1,2})(?::(\d{1,2}))?$", jam_str)
        if m_time:
            hour = int(m_time.group(1))
            minute = int(m_time.group(2))
            second = int(m_time.group(3) or 0)

    return (year, month, day, hour, minute, second, struk)

def is_kelapa_gading_struk(items):
    for item in items:
        outlet_upper = item.get("outlet", "").upper()
        prod_lower = item.get("produk", "").lower()
        pelanggan_lower = item.get("pelanggan", "").lower()
        if "KELAPA GADING" in outlet_upper or "frozen" in prod_lower or "kelapa gading" in pelanggan_lower:
            return True
    return False

BUILTIN_FROZEN_OKT_MAP = {
    880000: 'NAV Buah Batu Bandung',
    1490000: 'NAV Citilink Bandung',
    1454500: 'NAV Piset Bandung',
    3550000: 'NAV Citraland',
    2387500: 'NAV Artha Gading',
    2055000: 'NAV Bogor',
    405000: 'NAV Buah Batu Bandung',
    2190000: 'NAV Dago Bandung',
    810000: 'NAV Citilink Bandung',
    2500000: 'NAV Piset Bandung',
    862500: 'NAV Metro Bandung',
    1950000: 'NAV Blok M',
    321500: 'NAV Artha Gading',
    105000: 'NAV Citraland',
    1865000: 'NAV Artha Gading',
    2635000: 'NAV Citraland',
    1820000: 'NAV Bogor',
    1130000: 'NAV Buah Batu Bandung',
    2454500: 'NAV Citilink Bandung',
    2645000: 'NAV Piset Bandung',
    482500: 'NAV Metro Bandung',
    1242500: 'NAV Artha Gading',
    333000: 'NAV Citraland'
}

BUILTIN_FROZEN_NOV_MAP = {
    1962500: 'NAV Artha Gading',
    3427500: 'NAV Blok M',
    760000: 'NAV Buah Batu Bandung',
    1070000: 'NAV Dago Bandung',
    1050000: 'NAV Citilink Bandung',
    1675000: 'NAV Piset Bandung',
    690000: 'NAV Metro Bandung',
    2865000: 'NAV Bogor',
    3515000: 'NAV Citraland',
    1612500: 'NAV Artha Gading',
    1845000: 'NAV Artha Gading',
    727500: 'NAV Citraland',
    10585600: 'NAV Depok',
    810000: 'NAV Citilink Bandung',
    1380000: 'NAV Piset Bandung',
    802500: 'NAV Metro Bandung',
    1925000: 'NAV Bogor',
    960000: 'NAV Artha Gading',
    3955000: 'NAV Blok M',
    1080000: 'NAV Buah Batu Bandung',
    985000: 'NAV Dago Bandung',
    1690000: 'NAV Citilink Bandung',
    560000: 'NAV Metro Bandung',
    3290000: 'NAV Citraland',
    2710000: 'NAV Bogor',
    3010000: 'NAV Blok M'
}

def parse_frozen_report_file(wb):
    f_map = {}
    summary_ws = None
    for name in wb.sheetnames:
        if "summary" in name.lower():
            summary_ws = wb[name]
            break
    if not summary_ws:
        summary_ws = wb.active

    for r in range(1, summary_ws.max_row + 1):
        val_b = summary_ws.cell(r, 2).value
        val_c = summary_ws.cell(r, 3).value
        if val_b and val_c:
            cust_str = str(val_b).strip()
            if cust_str.lower().startswith("nav"):
                gross_clean = 0
                if isinstance(val_c, (int, float)):
                    gross_clean = float(val_c)
                else:
                    digits = re.sub(r"[^\d]", "", str(val_c))
                    if digits:
                        gross_clean = float(digits)
                if gross_clean > 0:
                    f_map[int(gross_clean)] = cust_str
    return f_map

def execute_process_file():
    uploaded_files = request.files.getlist("file")
    if not uploaded_files or uploaded_files[0].filename == "":
        return jsonify({"error": "File tidak ditemukan dalam request"}), 400

    target_sheet = request.form.get("sheet_name", "Nov").strip()
    batch_id = str(uuid.uuid4())[:8]

    orders = defaultdict(list)
    order_order = []
    dynamic_frozen_map = {}

    try:
        for file in uploaded_files:
            if not file.filename:
                continue
            raw_path = os.path.join(UPLOAD_DIR, f"{batch_id}_{file.filename}")
            file.save(raw_path)

            wb_raw = openpyxl.load_workbook(raw_path, data_only=True)
            ws_raw = wb_raw.active

            # Cek apakah ini file Report Penjualan Frozen (punya sheet summary atau tanpa kolom No. Struk)
            is_frozen_report = any("summary" in name.lower() for name in wb_raw.sheetnames)
            first_row_vals = [str(ws_raw.cell(1, col).value or "") for col in range(1, 10)]

            if is_frozen_report or ("No. Struk" not in first_row_vals and "Tanggal" not in first_row_vals):
                parsed_f = parse_frozen_report_file(wb_raw)
                if parsed_f:
                    dynamic_frozen_map.update(parsed_f)
                continue

            headers = {}
            for col in range(1, ws_raw.max_column + 1):
                val = ws_raw.cell(row=1, column=col).value
                if val:
                    headers[str(val).strip()] = col

            col_struk    = headers.get("No. Struk", 1)
            col_tanggal  = headers.get("Tanggal", 2)
            col_jam      = headers.get("Jam", 3)
            col_outlet   = headers.get("Nama Outlet", 4)
            col_pelanggan= headers.get("Nama Pelanggan", 6)
            col_produk   = headers.get("Produk", 7)
            col_qty      = headers.get("Jumlah Produk", 9)
            col_harga    = headers.get("Harga Per Produk", 11)
            col_disc_p   = headers.get("Diskon Produk", 14)
            col_disc_t   = headers.get("Diskon Transaksi", 16)
            col_tax      = headers.get("Pajak", 20)
            col_kode_byr = headers.get("Kode Pembayaran", 23)
            col_metode   = headers.get("Metode Pembayaran", 24)

            for r in range(2, ws_raw.max_row + 1):
                struk = ws_raw.cell(row=r, column=col_struk).value
                if not struk:
                    continue
                struk = str(struk).strip()
                if struk not in orders:
                    order_order.append(struk)

                outlet_val = str(ws_raw.cell(row=r, column=col_outlet).value or "WDF DEPOK").strip()
                row_data = {
                    "struk": struk,
                    "tanggal": str(ws_raw.cell(row=r, column=col_tanggal).value or ""),
                    "jam": str(ws_raw.cell(row=r, column=col_jam).value or ""),
                    "outlet": outlet_val,
                    "pelanggan": str(ws_raw.cell(row=r, column=col_pelanggan).value or "").strip(),
                    "produk": str(ws_raw.cell(row=r, column=col_produk).value or "").strip(),
                    "qty": float(ws_raw.cell(row=r, column=col_qty).value or 1),
                    "harga_satuan": float(ws_raw.cell(row=r, column=col_harga).value or 0),
                    "disc_produk": float(ws_raw.cell(row=r, column=col_disc_p).value or 0),
                    "disc_transaksi": float(ws_raw.cell(row=r, column=col_disc_t).value or 0),
                    "raw_pajak": float(ws_raw.cell(row=r, column=col_tax).value or 0),
                    "kode_bayar": str(ws_raw.cell(row=r, column=col_kode_byr).value or "").strip(),
                    "metode_bayar": str(ws_raw.cell(row=r, column=col_metode).value or "").strip()
                }
                orders[struk].append(row_data)

        # Pisahkan transaksi menjadi 2 kelompok:
        # 1. Kelompok WDF Depok & Reguler (dine-in, takeaway, cash, transfer, semanggi, bali)
        # 2. Kelompok WDF Kelapa Gading & Frozen (berada di bawah WDF Depok dengan 3 baris pemisah)
        depok_struks = [s for s in order_order if not is_kelapa_gading_struk(orders[s])]
        kg_struks = [s for s in order_order if is_kelapa_gading_struk(orders[s])]

        # Urutkan masing-masing kelompok secara kronologis (tanggal & jam ascending)
        depok_struks = sorted(depok_struks, key=lambda s: extract_sort_key(s, orders))
        kg_struks = sorted(kg_struks, key=lambda s: extract_sort_key(s, orders))

        struk_groups = []
        if depok_struks:
            struk_groups.append(("DEPOK", depok_struks))
        if kg_struks:
            struk_groups.append(("KELAPA_GADING", kg_struks))

        wb_out = openpyxl.Workbook()
        ws_out = wb_out.active
        ws_out.title = target_sheet

        font_bold = Font(name="Calibri", size=11, bold=True)
        font_title = Font(name="Calibri", size=13, bold=True)
        fill_header = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
        fill_total = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")
        border_thin = Side(border_style="thin", color="000000")
        border_box = Border(left=border_thin, right=border_thin, top=border_thin, bottom=border_thin)

        ws_out["A1"] = "Transaction History Report"
        ws_out["A1"].font = font_title
        ws_out["A2"] = "WDF PUSAT"
        ws_out["A2"].font = font_bold
        ws_out["N3"] = "Pembayaran"
        ws_out["N3"].font = font_bold

        header_cols = [
            ("A", "Faktur Number"), ("B", "Date"), ("C", "Outlet"), ("D", "Jam"),
            ("E", "Customer Name"), ("F", "Product"), ("G", "Qty"), ("H", "Harga Satuan"),
            ("I", "Harga"), ("J", "Gross sales"), ("K", "Disc"), ("L", "Tax"),
            ("M", "Net Sales"), ("N", "Tanggal"), ("O", "Dana Tunai"),
            ("P", "Dana Masuk Rek BCA"), ("Q", "Dana Masuk Rek PT"),
            ("R", "Dana Masuk Rek BRI"), ("S", "Nilai Admin Online"),
            ("T", "Nilai di Report Merchant")
        ]

        for col_letter, title in header_cols:
            cell = ws_out[f"{col_letter}4"]
            cell.value = title
            cell.font = font_bold
            cell.fill = fill_header
            cell.border = border_box
            cell.alignment = Alignment(horizontal="center", vertical="center")

        curr_row = 6
        start_data_row = curr_row

        preview_rows = []
        raw_rows_for_sync = []
        total_gross_nominal = 0
        total_net_nominal = 0

        for group_idx, (group_type, struk_list) in enumerate(struk_groups):
            if group_idx > 0:
                # 3 baris kosong pemisah antara WDF Depok dan WDF Kelapa Gading
                curr_row += 3
                raw_rows_for_sync.extend([[""] * 20, [""] * 20, [""] * 20])
                preview_rows.append({
                    "is_divider": True,
                    "title": "--- Pemisah 3 Baris Kosong: Kelompok Transaksi Frozen Kelapa Gading ---"
                })

            group_preview_count = 0
            for struk in struk_list:
                items = orders[struk]
                first_row_inv = curr_row
                last_row_inv = curr_row + len(items) - 1

                first_item = items[0]
                outlet_str = first_item["outlet"]
                outlet_upper = outlet_str.upper()
                kode_byr_lower = first_item["kode_bayar"].lower()
                metode_byr_upper = first_item["metode_bayar"].upper()
                pelanggan_str = first_item["pelanggan"]
                first_prod_lower = first_item["produk"].lower()

                is_kelapa_gading = ("KELAPA GADING" in outlet_upper) or ("frozen" in first_prod_lower) or any("frozen" in str(it.get("produk", "")).lower() for it in items)
                is_semanggi = ("SEMANGGI" in outlet_upper) or ("mall semanggi" in pelanggan_str.lower())
                is_bali = ("BALI" in outlet_upper)
                is_cash = (metode_byr_upper == "CASH") or ("cash" in kode_byr_lower)
                is_transfer = (metode_byr_upper == "TRANSFER") or ("tf" in kode_byr_lower) or ("wdf" in kode_byr_lower)
                is_nav_general = ("nav" in kode_byr_lower) or ("nav" in first_prod_lower) or ("nav" in pelanggan_str.lower())

                inv_gross_nominal = sum(it["qty"] * it["harga_satuan"] for it in items)
                raw_explicit_disc = sum(it["disc_produk"] + it["disc_transaksi"] for it in items)

                if is_kelapa_gading:
                    if pelanggan_str and "nav" in pelanggan_str.lower() and pelanggan_str.lower() != "nav kelapa gading":
                        customer_name = pelanggan_str
                    else:
                        # Cocokkan nama cabang dari Report Penjualan Frozen (berdasarkan nominal bruto faktur)
                        gross_key = int(round(inv_gross_nominal))
                        is_nov = target_sheet.lower().startswith("nov")
                        if is_nov:
                            matched_cust = dynamic_frozen_map.get(gross_key) or BUILTIN_FROZEN_NOV_MAP.get(gross_key) or BUILTIN_FROZEN_OKT_MAP.get(gross_key)
                        else:
                            matched_cust = dynamic_frozen_map.get(gross_key) or BUILTIN_FROZEN_OKT_MAP.get(gross_key) or BUILTIN_FROZEN_NOV_MAP.get(gross_key)

                        if matched_cust:
                            customer_name = matched_cust
                        elif pelanggan_str:
                            customer_name = f"NAV {pelanggan_str}"
                        else:
                            customer_name = "NAV Kelapa Gading"
                    transaction_type = "KELAPA_GADING"
                    rekening_label = "Rek PT"

                elif is_semanggi:
                    customer_name = "Mall Semanggi"
                    transaction_type = "MALL_SEMANGGI"
                    rekening_label = "Rek BRI/Mandiri"

                elif is_bali:
                    customer_name = "Bu Vivi Sovia"
                    transaction_type = "BALI"
                    rekening_label = "Rek BCA"

                elif is_cash:
                    customer_name = "CASH"
                    transaction_type = "CASH"
                    rekening_label = "Dana Tunai"

                elif is_transfer:
                    customer_name = "TRANSFER"
                    transaction_type = "TRANSFER"
                    rekening_label = "Rek BCA"

                elif is_nav_general or ("DEPOK" in outlet_upper):
                    customer_name = "NAV Depok"
                    transaction_type = "NAV_DEPOK"
                    rekening_label = "Rek PT"

                else:
                    customer_name = pelanggan_str or first_item["kode_bayar"] or first_item["metode_bayar"] or "OTHER"
                    transaction_type = "GENERAL"
                    rekening_label = "Rek PT"

                if transaction_type == "NAV_DEPOK":
                    disc_formula_str = f"=J{curr_row}*20%"
                    inv_disc_nominal = inv_gross_nominal * 0.20
                    tax_formula_str = "0"
                    inv_tax_nominal = 0.0

                elif transaction_type == "MALL_SEMANGGI":
                    disc_formula_str = f"=J{curr_row}*25%"
                    inv_disc_nominal = inv_gross_nominal * 0.25
                    tax_formula_str = "0"
                    inv_tax_nominal = 0.0

                elif transaction_type == "KELAPA_GADING":
                    disc_formula_str = "0"
                    inv_disc_nominal = 0.0
                    tax_formula_str = "0"
                    inv_tax_nominal = 0.0

                elif transaction_type in ["CASH", "TRANSFER"]:
                    if raw_explicit_disc > 0:
                        disc_formula_str = str(int(raw_explicit_disc))
                        inv_disc_nominal = raw_explicit_disc
                    else:
                        disc_formula_str = "0"
                        inv_disc_nominal = 0.0
                    tax_formula_str = f"=J{curr_row}*10%"
                    inv_tax_nominal = (inv_gross_nominal - inv_disc_nominal) * 0.10

                else:
                    disc_formula_str = "0"
                    inv_disc_nominal = 0.0
                    tax_formula_str = "0"
                    inv_tax_nominal = 0.0

                inv_net_nominal = inv_gross_nominal - inv_disc_nominal + inv_tax_nominal
                total_gross_nominal += inv_gross_nominal
                total_net_nominal += inv_net_nominal

                for idx, item in enumerate(items):
                    r = curr_row
                    ws_out[f"A{r}"] = item["struk"]
                    ws_out[f"B{r}"] = item["tanggal"]
                    ws_out[f"C{r}"] = item["outlet"]
                    ws_out[f"D{r}"] = item["jam"]
                    ws_out[f"E{r}"] = customer_name
                    ws_out[f"F{r}"] = item["produk"]
                    ws_out[f"G{r}"] = item["qty"]
                    ws_out[f"H{r}"] = item["harga_satuan"]
                    ws_out[f"I{r}"] = f"=G{r}*H{r}"

                    formula_gross = ""
                    formula_disc = ""
                    formula_tax = ""
                    formula_net = ""
                    admin_formula_str = ""

                    if idx == 0:
                        formula_gross = f"=SUM(I{r})" if first_row_inv == last_row_inv else f"=SUM(I{first_row_inv}:I{last_row_inv})"
                        ws_out[f"J{r}"] = formula_gross

                        formula_disc = disc_formula_str
                        if formula_disc == "0":
                            ws_out[f"K{r}"] = 0.0
                        else:
                            ws_out[f"K{r}"] = formula_disc

                        formula_tax = tax_formula_str
                        if formula_tax == "0":
                            ws_out[f"L{r}"] = 0.0
                        else:
                            ws_out[f"L{r}"] = formula_tax

                        formula_net = f"=J{r}-K{r}+L{r}"
                        ws_out[f"M{r}"] = formula_net
                        ws_out[f"N{r}"] = item["tanggal"]

                        if transaction_type == "CASH":
                            ws_out[f"O{r}"] = f"=M{r}"
                        elif transaction_type in ["TRANSFER", "BALI"]:
                            ws_out[f"P{r}"] = f"=M{r}"
                        elif transaction_type == "MALL_SEMANGGI":
                            admin_formula_str = f"=(M{r}*25%)+(M{r}*0.781%)"
                            ws_out[f"S{r}"] = admin_formula_str
                            ws_out[f"R{r}"] = f"=M{r}-S{r}"
                        else:
                            ws_out[f"Q{r}"] = f"=M{r}"

                    row_sync = [
                        item["struk"], item["tanggal"], item["outlet"], item["jam"],
                        customer_name, item["produk"], item["qty"], item["harga_satuan"],
                        f"=G{r}*H{r}",
                        formula_gross if idx == 0 else "",
                        formula_disc if idx == 0 else "",
                        formula_tax if idx == 0 else "",
                        formula_net if idx == 0 else "",
                        item["tanggal"] if idx == 0 else "",
                        f"=M{r}" if (idx == 0 and transaction_type == "CASH") else "",
                        f"=M{r}" if (idx == 0 and transaction_type in ["TRANSFER", "BALI"]) else "",
                        f"=M{r}" if (idx == 0 and transaction_type not in ["CASH", "TRANSFER", "BALI", "MALL_SEMANGGI"]) else "",
                        f"=M{r}-S{r}" if (idx == 0 and transaction_type == "MALL_SEMANGGI") else "",
                        admin_formula_str if idx == 0 else "",
                        ""
                    ]
                    raw_rows_for_sync.append(row_sync)

                    if group_preview_count < 12:
                        preview_rows.append({
                            "is_divider": False,
                            "is_first_in_struk": (idx == 0),
                            "struk": item["struk"],
                            "tanggal": item["tanggal"],
                            "outlet": item["outlet"],
                            "customer": customer_name,
                            "is_frozen": is_kelapa_gading,
                            "produk": item["produk"],
                            "qty": item["qty"],
                            "harga_satuan": item["harga_satuan"],
                            "formula_harga": f"=G{r}*H{r}",
                            "formula_gross": formula_gross,
                            "formula_disc": formula_disc if formula_disc != "0" else "0",
                            "formula_tax": formula_tax if formula_tax != "0" else "0",
                            "formula_net": formula_net,
                            "rekening": rekening_label if idx == 0 else ""
                        })
                        group_preview_count += 1

                    curr_row += 1

        last_data_row = curr_row - 1

        ws_out["A5"] = "TOTAL"
        ws_out["A5"].font = font_bold
        ws_out["A5"].fill = fill_total

        for c in ["I", "J", "K", "L", "M", "O", "P", "Q", "R", "S"]:
            cell = ws_out[f"{c}5"]
            cell.value = f"=SUM({c}{start_data_row}:{c}{last_data_row})"
            cell.font = font_bold
            cell.fill = fill_total
            cell.number_format = "#,##0"

        for r in range(start_data_row, last_data_row + 1):
            for col_name in ["G", "H", "I", "J", "K", "L", "M", "O", "P", "Q", "R", "S"]:
                ws_out[f"{col_name}{r}"].number_format = "#,##0"

        for col in ws_out.columns:
            col_letter = get_column_letter(col[0].column)
            max_len = max(len(str(cell.value or "")) for cell in col[:15])
            ws_out.column_dimensions[col_letter].width = max(max_len + 4, 12)

        output_filename = f"FERNOVA_Rekap_{target_sheet}_{batch_id}.xlsx"
        output_filepath = os.path.join(EXPORT_DIR, output_filename)
        wb_out.save(output_filepath)

        BATCH_CACHE[batch_id] = {
            "sheet_name": target_sheet,
            "rows": raw_rows_for_sync
        }

        return jsonify({
            "status": "success",
            "batch_id": batch_id,
            "sheet_name": target_sheet,
            "download_url": f"/api/download/{output_filename}",
            "download_param": f"/?download={output_filename}",
            "summary": {
                "total_struk": len(order_order),
                "total_items": sum(len(v) for v in orders.values()),
                "total_gross": int(total_gross_nominal),
                "total_net": int(total_net_nominal),
                "total_depok": len(depok_struks),
                "total_frozen": len(kg_struks),
                "total_frozen_gross": int(sum(sum(it["qty"] * it["harga_satuan"] for it in orders[s]) for s in kg_struks))
            },
            "preview_rows": preview_rows,
            "rows": raw_rows_for_sync
        })

    except Exception as e:
        return jsonify({"error": str(e)}), 500

def execute_sync():
    data = request.json or {}
    webhook_url = data.get("webhook_url") or DEFAULT_WEBHOOK_URL
    batch_id = data.get("batch_id")
    sheet_name = data.get("sheet_name", "Nov")
    rows = data.get("rows")

    # Validasi URL: jika user memasukkan link docs.google.com biasa atau kosong, gunakan DEFAULT_WEBHOOK_URL
    if not webhook_url or "docs.google.com/spreadsheets" in webhook_url:
        webhook_url = DEFAULT_WEBHOOK_URL

    if not rows and batch_id:
        batch_data = BATCH_CACHE.get(batch_id)
        if batch_data:
            rows = batch_data.get("rows")

    if not rows:
        return jsonify({"error": "Data batch tidak ditemukan atau sudah kadaluarsa. Silakan proses ulang file."}), 400

    payload = json.dumps({
        "sheet_name": sheet_name,
        "rows": rows
    }).encode("utf-8")

    req = urllib.request.Request(
        webhook_url,
        data=payload,
        headers={"Content-Type": "application/json"}
    )

    try:
        with urllib.request.urlopen(req, timeout=45) as resp:
            resp_body = resp.read().decode("utf-8")
            return jsonify({"status": "success", "message": "Data berhasil dikirim ke Google Spreadsheet", "google_response": resp_body})
    except Exception as e:
        return jsonify({"error": f"Gagal menghubungi Google Apps Script: {str(e)}"}), 500

def execute_download(filename):
    file_path = os.path.join(EXPORT_DIR, filename)
    if os.path.exists(file_path):
        return send_file(file_path, as_attachment=True, download_name=filename)
    return jsonify({"error": "File tidak ditemukan"}), 404

@app.route("/", methods=["GET", "POST"])
@app.route("/api", methods=["GET", "POST"])
@app.route("/api/index", methods=["GET", "POST"])
@app.route("/api/index.py", methods=["GET", "POST"])
@app.route("/api/process", methods=["GET", "POST"])
@app.route("/process", methods=["GET", "POST"])
@app.route("/api/sync-google-sheets", methods=["GET", "POST"])
@app.route("/sync-google-sheets", methods=["GET", "POST"])
def universal_handler():
    if request.method == "POST":
        if "file" in request.files or len(request.files) > 0:
            return execute_process_file()
        elif request.is_json:
            return execute_sync()

    dl_name = request.args.get("download")
    if not dl_name:
        orig_uri = request.headers.get("x-matched-path") or request.headers.get("x-vercel-matched-path") or request.path
        if "/download/" in orig_uri:
            dl_name = orig_uri.split("/download/")[-1]
    if dl_name:
        return execute_download(dl_name)

    return render_template_string(HTML_TEMPLATE, logo_uri=FERNOVA_LOGO_DATA_URI)

@app.route("/api/download/<filename>")
@app.route("/download/<filename>")
def download_route(filename):
    return execute_download(filename)

@app.route("/api/sync-google-sheets", methods=["POST"])
@app.route("/sync-google-sheets", methods=["POST"])
def sync_route():
    return execute_sync()
    return execute_sync()

@app.errorhandler(404)
def handle_404(e):
    if request.method == "POST":
        if "file" in request.files or len(request.files) > 0:
            return execute_process_file()
        elif request.is_json and "webhook_url" in (request.json or {}):
            return execute_sync()
    if request.method == "GET" and not request.path.startswith("/api/download"):
        return render_template_string(HTML_TEMPLATE, logo_uri=FERNOVA_LOGO_DATA_URI)
    return jsonify({"error": "Not found"}), 404

handler = app

if __name__ == "__main__":
    app.run(host="127.0.0.1", port=5000, debug=True)
