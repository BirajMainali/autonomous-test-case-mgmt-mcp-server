from typing import List, Dict, Any

import pandas as pd
from mcp.server.fastmcp import FastMCP
from pathlib import Path
import logging
import os

# Initialize the MCP server
mcp = FastMCP(
    name="test-case-mcp-server",
    instructions=(
        "This MCP server provides tools to manage test cases for automated testing. "
        "You can retrieve untested test cases and update their results after execution. "
        "Use the `get_test_case` tool to fetch a batch of test cases, and the `update_test_case` "
        "tool to record the results of executed tests."
    ),
)


def _get_test_case_document_path() -> Path:
    env_executable_path = os.getenv("executableDir")
    logging.info(f"env_executable_path={env_executable_path}")
    fall_back_path = os.getcwd()
    logging.info(f"fall_back_path={fall_back_path}")
    pwd = env_executable_path if env_executable_path else fall_back_path
    logging.info(f"pwd={pwd}")
    pwd = Path(pwd).resolve()
    test_case_document_path = pwd / "test_case_document.xlsx"

    if not test_case_document_path.exists():
        raise FileNotFoundError(
            f"Test case document not found at {test_case_document_path}. "
            "Please ensure the file exists before starting the server."
        )
    return test_case_document_path


@mcp.tool(
    name="get-batch-test-cases",
    title="Get batch test cases",
    description="Retrieve a batch of test cases for execution."
)
def get_test_case(skip: int, take: int, limit: int = 5) -> List[Dict[str, str]]:
    """
    Retrieve a batch of untested test cases for execution.
    This tool fetches a specified number of untested test cases from the test case document,
    skipping a certain number of cases and limiting the total number returned.

    Args:
        skip (int): Number of test cases to skip.
        take (int): Number of test cases to take after skipping.
        limit (int): Maximum number of test cases to return.
    """
    test_case_document_path = _get_test_case_document_path()

    df = pd.read_excel(test_case_document_path, engine='openpyxl')

    untested_df = df[df["status"].isnull()]

    result_df = untested_df.iloc[skip: skip + take].head(limit).reset_index(drop=True)
    # Ensure all required fields are strings and NaN replaced with empty string
    result_df = result_df[[
        "test_case_id",
        "test_case_name",
        "expected_result",
        "actual_result",
        "status"
    ]].fillna("")
    result_df["test_case_id"] = result_df["test_case_id"].astype(str)
    result_df["actual_result"] = result_df["actual_result"].astype(str)
    result_df["status"] = result_df["status"].astype(str)
    return result_df.to_dict(orient="records")


@mcp.tool(
    name="update-test-case-result",
    title="Update test case result",
    description="Update a test case with actual result and status after execution.",
)
def update_test_case(test_case_id: str, actual_result: str, status: str) -> bool:
    """
    Update a test case with actual result and status.

    Args:
        test_case_id (str): ID of the test case to update.
        actual_result (str): Output/result from the test.
        status (str): Test outcome: "passed", "failed", or "skipped".

    Returns:
        bool: True if update succeeds.
    """
    test_case_document_path = _get_test_case_document_path()
    df = pd.read_excel(test_case_document_path, engine='openpyxl')
    # Ensure test_case_id column is string for comparison
    df["test_case_id"] = df["test_case_id"].astype(str)
    if str(test_case_id) not in df["test_case_id"].values:
        raise ValueError(f"Test case with ID '{test_case_id}' not found.")
    # Update matching row
    df.loc[df["test_case_id"] == str(test_case_id), ["actual_result", "status"]] = [actual_result, status]
    # Save back to Excel
    df.to_excel(test_case_document_path, index=False, engine='openpyxl')
    return True


# Start the MCP server
if __name__ == "__main__":
    mcp.run(transport='stdio')
