import asyncio
from .generator import SEOContentGenerator

def main():
    generator = SEOContentGenerator()
    asyncio.run(generator.run())

if __name__ == "__main__":
    main()
