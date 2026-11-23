<?php
/**
 * Admin screen: connection status, credentials, test send and the log.
 *
 * @package m365-graph-mailer
 */

if ( ! defined( 'ABSPATH' ) ) {
	exit;
}

/**
 * Settings page under Settings -> Graph Mailer.
 */
class MGM_Settings {

	const SLUG  = 'mgm-graph-mailer';
	const GROUP = 'mgm_settings_group';

	/**
	 * Register hooks.
	 */
	public function hooks() {
		add_action( 'admin_menu', array( $this, 'menu' ) );
		add_action( 'admin_init', array( $this, 'register' ) );
		add_action( 'admin_post_mgm_test_email', array( $this, 'handle_test' ) );
		add_action( 'admin_notices', array( $this, 'failure_notice' ) );
	}

	/**
	 * Add the menu entry.
	 */
	public function menu() {
		add_options_page(
			__( 'Graph Mailer', 'm365-graph-mailer' ),
			__( 'Graph Mailer', 'm365-graph-mailer' ),
			'manage_options',
			self::SLUG,
			array( $this, 'render' )
		);
	}

	/**
	 * Register the settings blob.
	 */
	public function register() {
		register_setting(
			self::GROUP,
			'mgm_settings',
			array(
				'sanitize_callback' => array( $this, 'sanitize' ),
				'default'           => array(),
			)
		);
	}

	/**
	 * Keep constants authoritative and never overwrite a stored secret with blanks.
	 *
	 * @param array $input Submitted values.
	 * @return array
	 */
	public function sanitize( $input ) {
		$existing = get_option( 'mgm_settings', array() );
		$clean    = is_array( $existing ) ? $existing : array();

		foreach ( array( 'tenant_id', 'client_id', 'client_secret', 'from_address' ) as $key ) {
			if ( mgm_credential_is_constant( $key ) ) {
				unset( $clean[ $key ] );
				continue;
			}

			if ( ! isset( $input[ $key ] ) ) {
				continue;
			}

			$value = trim( (string) $input[ $key ] );

			// An empty secret field means "leave it alone", not "delete it".
			if ( 'client_secret' === $key && '' === $value ) {
				continue;
			}

			$clean[ $key ] = ( 'from_address' === $key ) ? sanitize_email( $value ) : sanitize_text_field( $value );
		}

		delete_transient( MGM_Graph_Client::TOKEN_TRANSIENT );

		return $clean;
	}

	/**
	 * Warn in wp-admin when recent sends have failed.
	 */
	public function failure_notice() {
		if ( ! current_user_can( 'manage_options' ) ) {
			return;
		}

		$failures = MGM_Log::failures_since( time() - DAY_IN_SECONDS );
		if ( $failures < 1 ) {
			return;
		}

		printf(
			'<div class="notice notice-error"><p><strong>%s</strong> %s <a href="%s">%s</a></p></div>',
			esc_html__( 'Graph Mailer:', 'm365-graph-mailer' ),
			esc_html(
				sprintf(
					/* translators: %d: number of failed emails */
					_n( '%d email failed to send in the last 24 hours.', '%d emails failed to send in the last 24 hours.', $failures, 'm365-graph-mailer' ),
					$failures
				)
			),
			esc_url( admin_url( 'options-general.php?page=' . self::SLUG ) ),
			esc_html__( 'View the log', 'm365-graph-mailer' )
		);
	}

	/**
	 * Send a test message.
	 */
	public function handle_test() {
		if ( ! current_user_can( 'manage_options' ) ) {
			wp_die( esc_html__( 'You are not allowed to do that.', 'm365-graph-mailer' ) );
		}

		check_admin_referer( 'mgm_test_email' );

		$to = isset( $_POST['mgm_test_to'] ) ? sanitize_email( wp_unslash( $_POST['mgm_test_to'] ) ) : '';
		if ( ! is_email( $to ) ) {
			$this->redirect_back( 'bad-address' );
		}

		$sent = wp_mail(
			$to,
			__( 'Graph Mailer test', 'm365-graph-mailer' ),
			sprintf(
				/* translators: 1: site name, 2: from address */
				__( "This is a test from %1\$s.\n\nIf you are reading it, order email is being delivered through Microsoft Graph as %2\$s.", 'm365-graph-mailer' ),
				get_bloginfo( 'name' ),
				mgm_get_credential( 'from_address' )
			)
		);

		$this->redirect_back( $sent ? 'sent' : 'failed' );
	}

	/**
	 * Return to the settings screen with a result flag.
	 *
	 * @param string $result Result slug.
	 */
	private function redirect_back( $result ) {
		wp_safe_redirect(
			add_query_arg(
				array(
					'page'       => self::SLUG,
					'mgm_result' => $result,
				),
				admin_url( 'options-general.php' )
			)
		);
		exit;
	}

	/**
	 * Render the page.
	 */
	public function render() {
		if ( ! current_user_can( 'manage_options' ) ) {
			return;
		}

		$result = isset( $_GET['mgm_result'] ) ? sanitize_key( wp_unslash( $_GET['mgm_result'] ) ) : ''; // phpcs:ignore WordPress.Security.NonceVerification.Recommended
		?>
		<div class="wrap">
			<h1><?php esc_html_e( 'Graph Mailer', 'm365-graph-mailer' ); ?></h1>

			<?php if ( 'sent' === $result ) : ?>
				<div class="notice notice-success"><p><?php esc_html_e( 'Test message accepted by Microsoft Graph.', 'm365-graph-mailer' ); ?></p></div>
			<?php elseif ( 'failed' === $result ) : ?>
				<div class="notice notice-error"><p><?php esc_html_e( 'Test message failed — see the log below for the reason.', 'm365-graph-mailer' ); ?></p></div>
			<?php elseif ( 'bad-address' === $result ) : ?>
				<div class="notice notice-error"><p><?php esc_html_e( 'That is not a valid email address.', 'm365-graph-mailer' ); ?></p></div>
			<?php endif; ?>

			<h2><?php esc_html_e( 'Connection', 'm365-graph-mailer' ); ?></h2>
			<?php $this->render_status(); ?>

			<h2><?php esc_html_e( 'Credentials', 'm365-graph-mailer' ); ?></h2>
			<p class="description">
				<?php esc_html_e( 'Anything defined in wp-config.php wins and is shown locked here. Keeping the client secret in wp-config keeps it out of the database.', 'm365-graph-mailer' ); ?>
			</p>
			<form method="post" action="options.php">
				<?php settings_fields( self::GROUP ); ?>
				<table class="form-table" role="presentation">
					<?php
					$this->field( 'tenant_id', __( 'Directory (tenant) ID', 'm365-graph-mailer' ) );
					$this->field( 'client_id', __( 'Application (client) ID', 'm365-graph-mailer' ) );
					$this->field( 'client_secret', __( 'Client secret', 'm365-graph-mailer' ), 'password' );
					$this->field( 'from_address', __( 'Send as mailbox', 'm365-graph-mailer' ) );
					?>
				</table>
				<?php submit_button(); ?>
			</form>

			<h2><?php esc_html_e( 'Send a test', 'm365-graph-mailer' ); ?></h2>
			<form method="post" action="<?php echo esc_url( admin_url( 'admin-post.php' ) ); ?>">
				<input type="hidden" name="action" value="mgm_test_email">
				<?php wp_nonce_field( 'mgm_test_email' ); ?>
				<input type="email" name="mgm_test_to" class="regular-text" required
					value="<?php echo esc_attr( wp_get_current_user()->user_email ); ?>">
				<?php submit_button( __( 'Send test email', 'm365-graph-mailer' ), 'secondary', 'submit', false ); ?>
			</form>

			<h2><?php esc_html_e( 'Recent activity', 'm365-graph-mailer' ); ?></h2>
			<?php $this->render_log(); ?>
		</div>
		<?php
	}

	/**
	 * Connection status block.
	 */
	private function render_status() {
		if ( ! mgm_is_configured() ) {
			printf(
				'<div class="notice notice-warning inline"><p>%s</p></div>',
				esc_html__( 'Not configured yet — WordPress is still using its default mailer.', 'm365-graph-mailer' )
			);

			return;
		}

		$check = ( new MGM_Graph_Client() )->check_access();

		if ( is_wp_error( $check ) ) {
			printf(
				'<div class="notice notice-error inline"><p><strong>%s</strong><br>%s</p></div>',
				esc_html__( 'Credentials rejected.', 'm365-graph-mailer' ),
				esc_html( $check->get_error_message() )
			);

			return;
		}

		printf(
			'<div class="notice notice-success inline"><p>%s <code>%s</code>%s</p><p class="description">%s</p></div>',
			esc_html__( 'Credentials valid. Configured to send as', 'm365-graph-mailer' ),
			esc_html( $check['address'] ),
			$check['display_name'] ? ' (' . esc_html( $check['display_name'] ) . ')' : '',
			esc_html__(
				'The app holds Mail.Send only, so it cannot read the directory to confirm the mailbox — that is intended. Use the test below to prove delivery.',
				'm365-graph-mailer'
			)
		);
	}

	/**
	 * One credential row.
	 *
	 * @param string $key   Credential key.
	 * @param string $label Field label.
	 * @param string $type  Input type.
	 */
	private function field( $key, $label, $type = 'text' ) {
		$locked = mgm_credential_is_constant( $key );
		$value  = mgm_get_credential( $key );

		if ( 'password' === $type && '' !== $value ) {
			$display = '';
		} else {
			$display = $value;
		}
		?>
		<tr>
			<th scope="row"><label for="mgm-<?php echo esc_attr( $key ); ?>"><?php echo esc_html( $label ); ?></label></th>
			<td>
				<input type="<?php echo esc_attr( $type ); ?>"
					id="mgm-<?php echo esc_attr( $key ); ?>"
					name="mgm_settings[<?php echo esc_attr( $key ); ?>]"
					value="<?php echo esc_attr( $display ); ?>"
					class="regular-text"
					autocomplete="off"
					<?php disabled( $locked ); ?>>
				<?php if ( $locked ) : ?>
					<p class="description"><?php esc_html_e( 'Set in wp-config.php.', 'm365-graph-mailer' ); ?></p>
				<?php elseif ( 'client_secret' === $key && '' !== $value ) : ?>
					<p class="description"><?php esc_html_e( 'A secret is stored. Leave blank to keep it.', 'm365-graph-mailer' ); ?></p>
				<?php endif; ?>
			</td>
		</tr>
		<?php
	}

	/**
	 * Recent log table.
	 */
	private function render_log() {
		$rows = MGM_Log::recent( 25 );

		if ( empty( $rows ) ) {
			printf( '<p>%s</p>', esc_html__( 'Nothing sent yet.', 'm365-graph-mailer' ) );

			return;
		}
		?>
		<table class="widefat striped">
			<thead>
				<tr>
					<th><?php esc_html_e( 'When', 'm365-graph-mailer' ); ?></th>
					<th><?php esc_html_e( 'To', 'm365-graph-mailer' ); ?></th>
					<th><?php esc_html_e( 'Subject', 'm365-graph-mailer' ); ?></th>
					<th><?php esc_html_e( 'Result', 'm365-graph-mailer' ); ?></th>
				</tr>
			</thead>
			<tbody>
			<?php foreach ( $rows as $row ) : ?>
				<tr>
					<td><?php echo esc_html( wp_date( 'j M Y, H:i', $row['time'] ) ); ?></td>
					<td><?php echo esc_html( $row['to'] ); ?></td>
					<td><?php echo esc_html( $row['subject'] ); ?></td>
					<td>
						<?php if ( 'sent' === $row['status'] ) : ?>
							<span style="color:#1a7f37;">&#10003; <?php esc_html_e( 'Sent', 'm365-graph-mailer' ); ?></span>
						<?php else : ?>
							<span style="color:#b32d2e;"><?php echo esc_html( ucfirst( $row['status'] ) ); ?></span>
							<?php if ( $row['detail'] ) : ?>
								<br><small><?php echo esc_html( $row['detail'] ); ?></small>
							<?php endif; ?>
						<?php endif; ?>
					</td>
				</tr>
			<?php endforeach; ?>
			</tbody>
		</table>
		<?php
	}
}
