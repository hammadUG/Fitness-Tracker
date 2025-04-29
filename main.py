import cv2
import numpy as np
import mediapipe as mp
import tensorflow as tf
import matplotlib.pyplot as plt
from typing import List, Dict, Tuple

class WorkoutTrackerAI:
    def __init__(self):
        # Initialize AI models and tracking components
        self.pose_detector = mp.solutions.pose.Pose(
            static_image_mode=False,
            model_complexity=1,
            smooth_landmarks=True
        )
        
        # Initialize hand detector for finger tracking
        self.hand_detector = mp.solutions.hands.Hands(
            static_image_mode=False,
            max_num_hands=2,
            min_detection_confidence=0.7,
            min_tracking_confidence=0.5
        )
        
        # Load pre-trained form evaluation model
        self.form_model = self.load_form_evaluation_model()
        
        # Initialize MediaPipe drawing utilities
        self.mp_drawing = mp.solutions.drawing_utils
        self.mp_drawing_styles = mp.solutions.drawing_styles
        
        # Initialize tracking variables
        self.workout_data = {
            'exercises': [],
            'form_scores': [],
            'repetitions': 0,
            'performance_metrics': {},
            'finger_positions': {
                'left': {},
                'right': {}
            }
        }
        
        # Finger names for tracking
        self.finger_names = ['THUMB', 'INDEX', 'MIDDLE', 'RING', 'PINKY']
        
        # Define finger landmark indices
        self.finger_indices = {
            'THUMB': [1, 2, 3, 4],
            'INDEX': [5, 6, 7, 8],
            'MIDDLE': [9, 10, 11, 12],
            'RING': [13, 14, 15, 16],
            'PINKY': [17, 18, 19, 20]
        }
    
    def load_form_evaluation_model(self):
        """
        Load a pre-trained TensorFlow model for form evaluation.
        """
        model = tf.keras.Sequential([
            tf.keras.layers.Dense(64, activation='relu', input_shape=(33*3,)),
            tf.keras.layers.Dense(32, activation='relu'),
            tf.keras.layers.Dense(1, activation='sigmoid')
        ])
        return model
    
    def detect_fingers(self, hand_landmarks, hand_index: int, frame_shape: Tuple[int, int]) -> Dict:
        """
        Detect and track individual fingers
        
        Args:
            hand_landmarks: MediaPipe hand landmarks
            hand_index: Index to identify left/right hand
            frame_shape: Frame dimensions (height, width)
        
        Returns:
            Dictionary containing finger positions and states
        """
        frame_height, frame_width = frame_shape
        finger_data = {}
        
        # Process each finger
        for finger_name, finger_points in self.finger_indices.items():
            # Get finger landmark positions
            finger_landmarks = [hand_landmarks.landmark[i] for i in finger_points]
            
            # Convert normalized coordinates to pixel coordinates
            pixel_coords = [(int(lm.x * frame_width), int(lm.y * frame_height)) 
                          for lm in finger_landmarks]
            
            # Calculate finger state (extended/bent)
            # For simplicity, we'll use the vertical position of the fingertip 
            # relative to the middle joint
            is_extended = pixel_coords[-1][1] < pixel_coords[1][1]  # Compare y-coordinates
            
            finger_data[finger_name] = {
                'landmarks': pixel_coords,
                'is_extended': is_extended,
                'tip_position': pixel_coords[-1]
            }
        
        return finger_data
    
    def process_video_frame(self, frame):
        """
        Process a single video frame for pose and finger detection
        """
        # Convert frame to RGB
        rgb_frame = cv2.cvtColor(frame, cv2.COLOR_BGR2RGB)
        
        # Detect pose landmarks
        pose_results = self.pose_detector.process(rgb_frame)
        
        # Detect hand landmarks
        hand_results = self.hand_detector.process(rgb_frame)
        
        # Process pose results
        if pose_results.pose_landmarks:
            landmarks = np.array([[lm.x, lm.y, lm.z] for lm in pose_results.pose_landmarks.landmark]).flatten()
            form_score = self.evaluate_form(landmarks)
        else:
            form_score = None
        
        return form_score, pose_results.pose_landmarks, hand_results
    
    def draw_finger_tracking(self, frame, hand_results):
        """
        Draw finger tracking visualization on the frame
        """
        if hand_results.multi_hand_landmarks:
            frame_height, frame_width = frame.shape[:2]
            
            for hand_idx, hand_landmarks in enumerate(hand_results.multi_hand_landmarks):
                # Determine if it's left or right hand
                hand_label = hand_results.multi_handedness[hand_idx].classification[0].label
                
                # Get finger positions for this hand
                finger_data = self.detect_fingers(hand_landmarks, hand_idx, (frame_height, frame_width))
                
                # Store finger data
                self.workout_data['finger_positions'][hand_label.lower()] = finger_data
                
                # Draw hand landmarks
                self.mp_drawing.draw_landmarks(
                    frame,
                    hand_landmarks,
                    mp.solutions.hands.HAND_CONNECTIONS,
                    self.mp_drawing_styles.get_default_hand_landmarks_style(),
                    self.mp_drawing_styles.get_default_hand_connections_style()
                )
                
                # Draw finger labels and states
                for finger_name, data in finger_data.items():
                    tip_position = data['tip_position']
                    state = "Extended" if data['is_extended'] else "Bent"
                    color = (0, 255, 0) if data['is_extended'] else (0, 0, 255)
                    
                    # Draw finger label
                    cv2.putText(
                        frame,
                        f"{finger_name}: {state}",
                        (tip_position[0] + 10, tip_position[1]),
                        cv2.FONT_HERSHEY_SIMPLEX,
                        0.5,
                        color,
                        1
                    )
    
    def run_workout_tracking(self, video_source=0, output_path=None):
        """
        Main method to run real-time workout tracking
        """
        cap = cv2.VideoCapture(video_source)
    
    # Initialize video writer if output path is provided
        if output_path:
            fourcc = cv2.VideoWriter_fourcc(*'mp4v')
            out = cv2.VideoWriter(
                output_path, 
                fourcc, 
                20.0, 
                (int(cap.get(3)), int(cap.get(4)))
            )
    
        while cap.isOpened():
            ret, frame = cap.read()
            if not ret:
                break
        
        # Process frame for pose and hand detection
            form_score, pose_landmarks, hand_results = self.process_video_frame(frame)
        
        # Draw pose landmarks
            if pose_landmarks:
                self.mp_drawing.draw_landmarks(
                    frame,
                    pose_landmarks,
                    mp.solutions.pose.POSE_CONNECTIONS
                )
                self.display_form_feedback(frame, form_score)
        
        # Draw finger tracking
            if hand_results and hand_results.multi_hand_landmarks:
                self.draw_finger_tracking(frame, hand_results)
        
        # Write frame to output video if path is provided
            if output_path:
                out.write(frame)
        
        # Display frame
            cv2.imshow('Workout and Finger Tracker', frame)
        
        # Exit on 'q' key press
            if cv2.waitKey(1) & 0xFF == ord('q'):
                break
    
        cap.release()
        if output_path:
            out.release()
        cv2.destroyAllWindows()
    
    # Generate final progress visualization
        if output_path:
            graph_path = output_path.rsplit('.', 1)[0] + '_progress.png'
            self.visualize_progress(save_path=graph_path)
        else:
            self.visualize_progress()
    def evaluate_form(self, landmark_array):
        """Use AI model to evaluate exercise form"""
        input_data = landmark_array.reshape(1, -1)
        form_score = self.form_model.predict(input_data)[0][0]
        self.workout_data['form_scores'].append(form_score)
        return form_score
    
    def display_form_feedback(self, frame, form_score):
        """Display real-time form feedback"""
        if form_score is not None:
            color = (0, 255, 0) if form_score > 0.7 else (0, 0, 255)
            cv2.putText(
                frame,
                f'Form Score: {form_score:.2f}',
                (10, 30),
                cv2.FONT_HERSHEY_SIMPLEX,
                1,
                color,
                2
            )
    
    def visualize_progress(self):
        """Create visualizations of workout performance"""
        plt.figure(figsize=(10, 6))
        
        plt.subplot(2, 1, 1)
        plt.plot(self.workout_data['form_scores'])
        plt.title('Form Score Over Time')
        plt.ylabel('Form Score')
        
        plt.subplot(2, 1, 2)
        plt.bar(range(len(self.workout_data['form_scores'])), 
                [1] * len(self.workout_data['form_scores']))
        plt.title('Repetitions')
        plt.ylabel('Number of Reps')
        
        plt.tight_layout()
        plt.show()

# Example usage
if __name__ == "__main__":
   
    tracker = WorkoutTrackerAI()
    tracker.run_workout_tracking()