import asyncio
import json
import os
from contextlib import AsyncExitStack
from dotenv import load_dotenv
from google import genai
from google.genai import types
from mcp import ClientSession, StdioServerParameters
from mcp.client.stdio import stdio_client

load_dotenv()

async def run_agent(prompt: str) -> str:
    gemini = genai.Client(api_key=os.environ["GEMINI_API_KEY"])
    exit_stack = AsyncExitStack()

    server_params = StdioServerParameters(
        command="python",
        args=["excel_server.py"],
    )
    stdio_transport = await exit_stack.enter_async_context(stdio_client(server_params))
    read_stream, write_stream = stdio_transport
    session = await exit_stack.enter_async_context(ClientSession(read_stream, write_stream))
    await session.initialize()

    try:
        tools_resp = await session.list_tools()

        # Convert MCP tool schemas into Gemini FunctionDeclarations
        declarations = [
            types.FunctionDeclaration(
                name=t.name,
                description=t.description or "",
                parameters_json_schema=t.inputSchema,
            )
            for t in tools_resp.tools
        ]
        gemini_tools = [types.Tool(function_declarations=declarations)]

        contents: list[types.Content] = [
            types.Content(role="user", parts=[types.Part.from_text(text=prompt)])
        ]

        for _ in range(8):
            response = gemini.models.generate_content(
                model="gemini-3.5-flash",
                contents=contents,
                config=types.GenerateContentConfig(
                    tools=gemini_tools,
                    temperature=0.2,
                ),
            )

            candidate = response.candidates[0]
            contents.append(candidate.content)

            fn_calls = [
                part.function_call
                for part in candidate.content.parts
                if part.function_call is not None
            ]
            if not fn_calls:
                return response.text or ""

            tool_parts: list[types.Part] = []
            for call in fn_calls:
                result = await session.call_tool(call.name, arguments=dict(call.args or {}))
                payload = [
                    item.model_dump() if hasattr(item, "model_dump") else {"text": str(item)}
                    for item in result.content
                ]
                tool_parts.append(
                    types.Part.from_function_response(
                        name=call.name,
                        response={"result": json.dumps(payload)},
                    )
                )

            contents.append(types.Content(role="tool", parts=tool_parts))

        return "Stopped after max tool iterations."
    finally:
        await exit_stack.aclose()

if __name__ == "__main__":
    answer = asyncio.run(
        run_agent("Inspect sales.xlsx, list its sheets, and summarize the first 25 rows of the main sheet.")
    )
    print(answer)
