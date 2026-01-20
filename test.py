import asyncio
from crawl4ai import *

async def main():
    async with AsyncWebCrawler() as crawler:
        result = await crawler.arun(
            url="https://www.autoscout24.com/lst?sort=standard&desc=0&ustate=N%2CU&atype=C&cy=D%2CA%2CI%2CB%2CNL%2CE%2CL%2CF&cat=&damaged_listing=exclude&source=homepage_search-mask",
        )
        print(result.markdown)

if __name__ == "__main__":
    asyncio.run(main())