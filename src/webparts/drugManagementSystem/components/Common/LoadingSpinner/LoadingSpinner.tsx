import * as React from 'react';
import { Spinner, SpinnerSize } from '@fluentui/react';
import styles from './LoadingSpinner.module.scss';

const LoadingSpinner: React.FC = () => (
  <div className={styles.spinnerContainer} role="alert" aria-live="assertive">
    <Spinner size={SpinnerSize.large} label="Loading..." ariaLive="assertive" />
  </div>
);

export default LoadingSpinner;
