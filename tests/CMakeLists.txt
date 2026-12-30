# The tests of WfcGit, for WFC's build, which adds this folder: they need its
# target `wfc`, and git on the PATH.
add_test(
  NAME TC-GIT-class
  COMMAND
    "${CMAKE_COMMAND}" "-DWFC=$<TARGET_FILE:wfc>"
    "-DSCRATCH=${CMAKE_BINARY_DIR}/git-class" -P
    "${CMAKE_CURRENT_SOURCE_DIR}/run_git_test.cmake"
)
# The same class as an ActiveX DLL.
add_test(
  NAME TC-GIT-library
  COMMAND
    "$<TARGET_FILE:wfc>" check "${CMAKE_CURRENT_SOURCE_DIR}/../wfcgit.vbp"
)
set_tests_properties(
  TC-GIT-class
  TC-GIT-library
  PROPERTIES LABELS "integration;git" TIMEOUT 300
)
