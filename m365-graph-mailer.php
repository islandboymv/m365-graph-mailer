<?php
/**
 * Plugin Name: Graph Mailer for Microsoft 365
 * Plugin URI:  https://github.com/islandboymv/m365-graph-mailer
 * Description: Sends all WordPress and WooCommerce email through the Microsoft Graph API using
 *              application-only authentication — the site authenticates as a registered app, not as a
 *              person, so no mailbox password is involved and delivery survives password changes and
 *              staff turnover. Scope the app to a single mailbox with an Exchange Application Access
 *              Policy. Keeps an audit log of every send.
 * Author:      Islandboy
 * Version:     0.2.0
 * Requires at least: 6.0
 * Requires PHP: 7.4
 * WC requires at least: 7.0
 * WC tested up to: 10.8
 * Text Domain: m365-graph-mailer
 * License:     GPL-2.0-or-later
 */

if ( ! defined( 'ABSPATH' ) ) {
	exit;
}

define( 'MGM_VERSION', '0.2.0' );
define( 'MGM_FILE', __FILE__ );
define( 'MGM_PATH', plugin_dir_path( __FILE__ ) );
define( 'MGM_URL', plugin_dir_url( __FILE__ ) );

require_once MGM_PATH . 'includes/class-mgm-log.php';
require_once MGM_PATH . 'includes/class-mgm-graph-client.php';
require_once MGM_PATH . 'includes/class-mgm-mailer.php';
require_once MGM_PATH . 'includes/class-mgm-settings.php';

/*
 * Self-update from GitHub Releases. To ship an update: bump the Version header,
 * commit and push to main; the release workflow tags and publishes it.
 */
if ( file_exists( MGM_PATH . 'lib/plugin-update-checker/plugin-update-checker.php' ) ) {
	require_once MGM_PATH . 'lib/plugin-update-checker/plugin-update-checker.php';
	\YahnisElsts\PluginUpdateChecker\v5\PucFactory::buildUpdateChecker(
		'https://github.com/islandboymv/m365-graph-mailer/',
		MGM_FILE,
		'm365-graph-mailer'
	);
}

/**
 * Read a credential, preferring a wp-config constant over the database.
 *
 * Constants are the recommended home for the client secret: they stay out of the
 * options table, out of database exports, and out of anything that dumps options.
 *
 * @param string $key One of tenant_id, client_id, client_secret, from_address.
 * @return string
 */
function mgm_get_credential( $key ) {
	$constants = array(
		'tenant_id'     => 'MGM_TENANT_ID',
		'client_id'     => 'MGM_CLIENT_ID',
		'client_secret' => 'MGM_CLIENT_SECRET',
		'from_address'  => 'MGM_FROM_ADDRESS',
	);

	if ( isset( $constants[ $key ] ) && defined( $constants[ $key ] ) ) {
		return (string) constant( $constants[ $key ] );
	}

	$options = get_option( 'mgm_settings', array() );

	return isset( $options[ $key ] ) ? (string) $options[ $key ] : '';
}

/**
 * Whether a credential is pinned in wp-config rather than the database.
 *
 * @param string $key Credential key.
 * @return bool
 */
function mgm_credential_is_constant( $key ) {
	$constants = array(
		'tenant_id'     => 'MGM_TENANT_ID',
		'client_id'     => 'MGM_CLIENT_ID',
		'client_secret' => 'MGM_CLIENT_SECRET',
		'from_address'  => 'MGM_FROM_ADDRESS',
	);

	return isset( $constants[ $key ] ) && defined( $constants[ $key ] );
}

/**
 * True when every credential needed to send is present.
 *
 * @return bool
 */
function mgm_is_configured() {
	foreach ( array( 'tenant_id', 'client_id', 'client_secret', 'from_address' ) as $key ) {
		if ( '' === mgm_get_credential( $key ) ) {
			return false;
		}
	}

	return true;
}

/**
 * Declare WooCommerce feature compatibility.
 *
 * This plugin only replaces mail delivery — it never reads or writes orders and
 * adds nothing to cart or checkout — so it is compatible with both HPOS and the
 * block-based cart/checkout. Without this, WooCommerce lists it as "uncertain"
 * and warns the admin.
 */
add_action( 'before_woocommerce_init', function () {
	if ( class_exists( \Automattic\WooCommerce\Utilities\FeaturesUtil::class ) ) {
		\Automattic\WooCommerce\Utilities\FeaturesUtil::declare_compatibility( 'custom_order_tables', MGM_FILE, true );
		\Automattic\WooCommerce\Utilities\FeaturesUtil::declare_compatibility( 'cart_checkout_blocks', MGM_FILE, true );
	}
} );

add_action(
	'plugins_loaded',
	function () {
		MGM_Log::init();
		( new MGM_Mailer() )->hooks();

		if ( is_admin() ) {
			( new MGM_Settings() )->hooks();
		}
	}
);

register_activation_hook(
	MGM_FILE,
	function () {
		MGM_Log::install();
	}
);
