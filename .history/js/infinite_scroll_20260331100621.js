//===================================================
// File: infinite_scroll.js
// Pure JavaScript infinite scroll with AJAX
//===================================================

var InfiniteScroll = (function() {
    'use strict';
    
    // Configuration
    var config = {
        containerId: 'product-list',
        endpoint: 'ajax_handler.asp',
        pageSize: 50,
        lastId: 0,
        loading: false,
        hasMore: true,
        threshold: 200 // pixels from bottom to trigger load
    };
    
    // State
    var isLoading = false;
    var hasMoreData = true;
    var lastIdLoaded = 0;
    
    // Initialize
    function init(options) {
        // Merge options
        for (var key in options) {
            if (options.hasOwnProperty(key)) {
                config[key] = options[key];
            }
        }
        
        // Add scroll event listener
        window.addEventListener('scroll', onScroll);
        
        // Initial load
        loadMore();
    }
    
    // Scroll event handler
    function onScroll() {
        if (!hasMoreData || isLoading) return;
        
        var scrollPosition = window.innerHeight + window.pageYOffset;
        var documentHeight = document.documentElement.scrollHeight;
        
        if (scrollPosition >= documentHeight - config.threshold) {
            loadMore();
        }
    }
    
    // Load more data via AJAX
    function loadMore() {
        if (isLoading || !hasMoreData) return;
        
        isLoading = true;
        showLoader(true);
        
        var xhr = new XMLHttpRequest();
        var url = config.endpoint + '?action=load_products&pageSize=' + config.pageSize + '&lastId=' + lastIdLoaded;
        
        xhr.open('GET', url, true);
        xhr.onreadystatechange = function() {
            if (xhr.readyState === 4) {
                handleResponse(xhr);
            }
        };
        xhr.send();
    }
    
    // Handle AJAX response
    function handleResponse(xhr) {
        isLoading = false;
        showLoader(false);
        
        if (xhr.status === 200) {
            try {
                var response = JSON.parse(xhr.responseText);
                
                if (response.success) {
                    // Append items to container
                    appendItems(response.data);
                    
                    // Update pagination state
                    lastIdLoaded = response.lastId || 0;
                    hasMoreData = response.hasMore || false;
                    
                    // If no more data, remove scroll listener
                    if (!hasMoreData) {
                        window.removeEventListener('scroll', onScroll);
                        showEndMessage();
                    }
                } else {
                    showError(response.error || 'Unknown error');
                }
            } catch (e) {
                showError('Invalid response format');
            }
        } else {
            showError('Server error: ' + xhr.status);
        }
    }
    
    // Append items to container
    function appendItems(items) {
        var container = document.getElementById(config.containerId);
        if (!container) return;
        
        var html = '';
        for (var i = 0; i < items.length; i++) {
            var item = items[i];
            html += '<div class="product-item" data-id="' + item.product_id + '">';
            html += '<div class="product-info">';
            html += '<h3>' + escapeHtml(item.name) + '</h3>';
            html += '<p>Category: ' + escapeHtml(item.category || 'N/A') + '</p>';
            html += '<p>Price: $' + formatPrice(item.price) + '</p>';
            html += '<small>Created: ' + formatDate(item.created_at) + '</small>';
            html += '</div>';
            html += '</div>';
        }
        
        container.insertAdjacentHTML('beforeend', html);
    }
    
    // Show/hide loader
    function showLoader(show) {
        var loader = document.getElementById('loader');
        if (!loader) {
            if (show) {
                loader = document.createElement('div');
                loader.id = 'loader';
                loader.className = 'loader';
                loader.innerHTML = 'Loading...';
                document.body.appendChild(loader);
            }
        } else {
            loader.style.display = show ? 'block' : 'none';
        }
    }
    
    // Show end message
    function showEndMessage() {
        var container = document.getElementById(config.containerId);
        if (container) {
            var endMsg = document.createElement('div');
            endMsg.className = 'end-message';
            endMsg.innerHTML = 'No more items to load';
            container.appendChild(endMsg);
        }
    }
    
    // Show error message
    function showError(message) {
        var errorDiv = document.getElementById('error-message');
        if (!errorDiv) {
            errorDiv = document.createElement('div');
            errorDiv.id = 'error-message';
            errorDiv.className = 'error-message';
            document.body.insertBefore(errorDiv, document.body.firstChild);
        }
        errorDiv.innerHTML = 'Error: ' + escapeHtml(message);
        errorDiv.style.display = 'block';
        
        setTimeout(function() {
            errorDiv.style.display = 'none';
        }, 5000);
    }
    
    // Helper: Escape HTML
    function escapeHtml(text) {
        if (!text) return '';
        var map = {
            '&': '&amp;',
            '<': '&lt;',
            '>': '&gt;',
            '"': '&quot;',
            "'": '&#39;'
        };
        return text.replace(/[&<>"']/g, function(m) { return map[m]; });
    }
    
    // Helper: Format price
    function formatPrice(price) {
        return parseFloat(price).toFixed(2);
    }
    
    // Helper: Format date
    function formatDate(dateString) {
        if (!dateString) return 'N/A';
        var date = new Date(dateString);
        return date.toLocaleDateString() + ' ' + date.toLocaleTimeString();
    }
    
    // Public API
    return {
        init: init,
        loadMore: loadMore
    };
})();

// Auto-initialize when DOM is ready
document.addEventListener('DOMContentLoaded', function() {
    InfiniteScroll.init({
        containerId: 'product-list',
        endpoint: 'ajax_handler.asp',
        pageSize: 50,
        threshold: 200
    });
});