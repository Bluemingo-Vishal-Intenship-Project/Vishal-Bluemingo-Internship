"""Quick test to verify Gemini API is working."""

import os
import sys

# Set API key from command line or environment
api_key = sys.argv[1] if len(sys.argv) > 1 else os.getenv("GEMINI_API_KEY", "")

if not api_key:
    print("ERROR: No API key provided")
    print("Usage: python test_llm.py YOUR_API_KEY")
    print("Or set: $env:GEMINI_API_KEY='your-key'")
    sys.exit(1)

try:
    import google.generativeai as genai
    
    print("Setting up Gemini API...")
    genai.configure(api_key=api_key)
    
    print("Testing API connection...")
    print("Listing available models...")
    
    # List available models
    try:
        models = genai.list_models()
        print("Available models:")
        for m in models:
            if 'generateContent' in m.supported_generation_methods:
                print(f"  - {m.name}")
    except Exception as e:
        print(f"Could not list models: {e}")
    
    # Try latest available models
    model_names = [
        "models/gemini-2.5-flash",
        "models/gemini-2.0-flash",
        "models/gemini-2.5-pro",
        "models/gemini-flash-latest",
        "models/gemini-pro-latest",
    ]
    model = None
    for model_name in model_names:
        try:
            model = genai.GenerativeModel(model_name)
            print(f"Trying model: {model_name}")
            response = model.generate_content("Say hello in one word.")
            print(f"SUCCESS with model: {model_name}")
            break
        except Exception as e:
            print(f"Failed with {model_name}: {str(e)[:100]}")
            continue
    
    if not model:
        print("ERROR: No available model found. Check your API key and internet connection.")
        sys.exit(1)
    
    response = model.generate_content("Say 'Hello, LLM is working!' in one sentence.")
    
    print("SUCCESS! API is working!")
    print(f"Response: {response.text}")
    print("\nYour LLM integration is ready to use!")
    print("\nNext steps:")
    print("1. Set environment variables:")
    print('   $env:GEMINI_API_KEY="AIzaSyD3vwgCs469-RAeJaJwzN4JwlI7GPBGPWs"')
    print('   $env:USE_LLM="true"')
    print("2. Run: python desktop_app.py")
    
except ImportError:
    print("ERROR: google-generativeai not installed")
    print("Run: pip install google-generativeai")
    sys.exit(1)
except Exception as e:
    print(f"ERROR: {e}")
    print("\nPossible issues:")
    print("- Invalid API key")
    print("- No internet connection")
    print("- API quota exceeded")
    sys.exit(1)

