# Runs GitTests.vbp in an empty folder and compares what it prints.
# Usage: cmake -DWFC=<wfc> -DSCRATCH=<folder> -P run_git_test.cmake
cmake_minimum_required(VERSION 3.28)
file(REMOVE_RECURSE "${SCRATCH}")
file(MAKE_DIRECTORY "${SCRATCH}/a folder")
file(TO_NATIVE_PATH "${SCRATCH}/a folder" folder)
# Settings of the user, and the repository whose hook runs this test, stay out.
foreach(
  name
  GIT_DIR
  GIT_COMMON_DIR
  GIT_WORK_TREE
  GIT_INDEX_FILE
  GIT_PREFIX
  GIT_OBJECT_DIRECTORY
  GIT_AUTHOR_NAME
  GIT_AUTHOR_EMAIL
  GIT_AUTHOR_DATE
  GIT_COMMITTER_NAME
  GIT_COMMITTER_EMAIL
  GIT_COMMITTER_DATE
  GIT_EDITOR
  GIT_CONFIG_PARAMETERS
  GIT_CONFIG_COUNT
)
  unset(ENV{${name}})
endforeach()
set(ENV{GIT_CONFIG_GLOBAL} "${SCRATCH}/none")
set(ENV{GIT_CONFIG_NOSYSTEM} 1)
set(ENV{LC_ALL} C)
execute_process(
  COMMAND
    "${WFC}" --native "${CMAKE_CURRENT_LIST_DIR}/GitTests.vbp" -- "${folder}"
  OUTPUT_VARIABLE actual
  ERROR_VARIABLE problems
  RESULT_VARIABLE code
)
string(REPLACE "\r" "" actual "${actual}")
string(REPLACE "${folder}" "@DIR@" actual "${actual}")
if(DEFINED ACTUAL)
  file(WRITE "${ACTUAL}" "${actual}")
endif()
file(READ "${CMAKE_CURRENT_LIST_DIR}/GitTests.expected" expected)
string(REPLACE "\r" "" expected "${expected}")
if(NOT actual STREQUAL expected OR NOT code EQUAL 0)
  message(
    FATAL_ERROR
    "--- expected ---\n${expected}\n--- actual (${code}) ---\n${actual}\n${problems}"
  )
endif()
