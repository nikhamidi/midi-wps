/**
 * Input: response data and error information
 * Output: standard response object
 * Pos: macOS add-in response helpers. If you change this file, update this header and the README in its folder.
 * Response helpers
 * One shared response format, do not change it
 */

function success(data) {
    return {
        success: true,
        data: data || {},
        error: null
    };
}

function error(message) {
    return {
        success: false,
        data: null,
        error: message || 'Unknown error'
    };
}

function timeout(operation) {
    return {
        success: false,
        data: null,
        error: (operation ? operation + ' timed out' : 'Operation timed out') + ', try again later'
    };
}

function paramError(message) {
    return {
        success: false,
        data: null,
        error: 'Invalid argument: ' + (message || 'check the input')
    };
}

// export
if (typeof module !== 'undefined' && module.exports) {
    module.exports = { success, error, timeout, paramError };
}
