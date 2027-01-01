/**
 * Input: general action and parameters
 * Output: result of the general operation
 * Pos: macOS add-in general handler. If you change this file, update this header and the README in its folder.
 * General operation handler
 * Handles general cross-app operations
 */

function handleCommon(action, params) {
    // TODO: implement the general operations
    return { success: false, error: 'Not implemented: ' + action };
}

if (typeof module !== 'undefined' && module.exports) {
    module.exports = { handleCommon };
}
