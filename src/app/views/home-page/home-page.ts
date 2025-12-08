import { Component, OnInit } from '@angular/core';
import { CommonModule } from '@angular/common';
import { RouterLink } from '@angular/router';

interface Particle {
  x: number;
  delay: number;
  duration: number;
}

@Component({
  selector: 'app-home-page',
  imports: [CommonModule, RouterLink],
  templateUrl: './home-page.html',
  styleUrl: './home-page.css',
})
export class HomePage implements OnInit {
  titleWords: string[][] = [];
  particles: Particle[] = [];

  ngOnInit() {
    this.titleWords = ['Liquid', 'Docs'].map(word => word.split(''));
    
    // Generate random particles
    for (let i = 0; i < 20; i++) {
      this.particles.push({
        x: Math.random() * 100,
        delay: Math.random() * 5,
        duration: 3 + Math.random() * 4
      });
    }
  }
}
