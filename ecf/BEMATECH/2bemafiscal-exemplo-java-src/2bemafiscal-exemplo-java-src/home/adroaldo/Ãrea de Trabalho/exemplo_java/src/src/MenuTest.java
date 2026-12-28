import java.awt.*;
import java.net.*;

import javax.swing.*;

public class MenuTest 
{
	public static void main(String[] args) 
	{
		MenuFrame menuFrame = new MenuFrame();
		URL Wallpaper = MenuTest.class.getClassLoader().getResource("Bematech.png");  
		final ImageIcon imageIcon = new ImageIcon(Wallpaper);

		JTextArea textArea = new JTextArea() 
		{
			Image image = imageIcon.getImage();
			{
				setOpaque(false);
			}
			public void paintComponent (Graphics g) 
			{
					g.drawImage(image, 0, 0, this);
					super.paintComponent(g);
			}
		};
		
		JScrollPane scrollPane = new JScrollPane(textArea);
		Container content = menuFrame.getContentPane();
		content.add(scrollPane, BorderLayout.CENTER);
		textArea.setEditable(false);
		menuFrame.setDefaultCloseOperation(JFrame.EXIT_ON_CLOSE);
		menuFrame.setResizable(false);
		menuFrame.setSize(900, 500);
		menuFrame.setLocationRelativeTo(null);
		menuFrame.setVisible(true);
	}
}
