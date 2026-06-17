from SmartApi import SmartConnect
import pyotp
import json
import credentials as cr

obj = SmartConnect(api_key=cr.api_key)
data = obj.generateSession(cr.username, cr.pwd, pyotp.TOTP(cr.token).now())

if data and data.get("status"):
    print("Login successful!")
    
    # Extract tokens
    tokens = {
        "jwtToken": data['data']['jwtToken'],
        "refreshToken": data['data']['refreshToken'],
        "feedToken": data['data'].get('feedToken') or obj.getfeedToken()
    }
    
    # Save tokens to a separate file
    with open("tokens.json", "w") as f:
        json.dump(tokens, f, indent=4)
        
    print("Tokens saved successfully to 'tokens.json'.")
    
    # Fetch and print profile
    res = obj.getProfile(tokens["jwtToken"])
    print("Profile info:")
    print(res)
else:
    print("Login failed:")
    print(data)
